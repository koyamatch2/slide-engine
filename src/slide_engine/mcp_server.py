"""Official Model Context Protocol (MCP) server for Slide Engine.

Exposes three progressive-disclosure and closed-loop tools over stdio transport:
- get_slide_catalog: lightweight template catalog and deck composition principles.
- get_template_contracts: per-template schemas, rules, and static floor limits (1..10 templates).
- audit_and_render: Tier 1 validation, real-box FieldCapacity triage, Tier 2 lint, and gated PPTX output.
"""

from __future__ import annotations

import importlib.resources
from collections.abc import Mapping, Sequence
from functools import cache
from pathlib import Path
from typing import TYPE_CHECKING, Any, Final, NoReturn, cast

from slide_engine.audit import (
    CATALOG_KEYS,
    EXPANSION_GUIDANCE,
    DeckAuditResult,
    LayoutMode,
    RulesBundle,
    audit_deck,
    extract_static_floors,
    find_expansion_candidates,
    validate_rules_bundle,
)
from slide_engine.controller import (
    MAX_INPUT_BYTES,
    CliUsageError,
    InputSizeError,
    PresentationDeck,
    StrictArgumentParser,
    emit_stderr_json,
    format_deck_load_error,
    format_engine_error,
    generate_presentation,
    natural_sort_key,
    serialize_presentation_bytes,
)

if TYPE_CHECKING:
    from mcp.server.fastmcp import FastMCP

__all__ = [
    "MAX_CONTRACT_TEMPLATES",
    "audit_and_render",
    "create_mcp_server",
    "get_slide_catalog",
    "get_template_contracts",
    "main",
]

MAX_CONTRACT_TEMPLATES: Final[int] = 10

_BUNDLED_RULES_NAME: Final[str] = "_rules_bundle.json"
_SERVER_INSTRUCTIONS: Final[str] = (
    "Slide Engine MCP workflow: "
    "(1) Call get_slide_catalog to choose 3-5 templates and confirm deck grammar. "
    "(2) Call get_template_contracts with only the chosen template_ids (max 10) to load exact schemas and floor limits. "
    "(3) Call audit_and_render with the deck JSON object and optional output_path (.pptx) to inspect real-box capacities "
    "(over_budget_fields, lint_issues, expansion_candidates), refine text in 1-2 turns, and write the final .pptx."
)
_LIMITS_NOTE: Final[str] = (
    "limits[*].rec_chars are worst-case static floors (max columns/items, shortest period span). "
    "Wider actual cells (fewer columns, col_widths weights, merged timeline bars) provide larger real-box capacities "
    "reported by audit_and_render."
)


@cache
def _load_rules_bundle_cached() -> RulesBundle:
    """Read, validate, and cache immutable build-time rules bundle."""
    raw_bytes: bytes | None = None
    bundled = importlib.resources.files("slide_engine").joinpath(_BUNDLED_RULES_NAME)
    if bundled.is_file():
        raw_bytes = bundled.read_bytes()
    else:
        fallback = Path(__file__).resolve().parents[2] / "artifacts" / "ai_slide_rules.json"
        if fallback.is_file():
            with fallback.open("rb") as fh:
                raw_bytes = fh.read()
    if raw_bytes is None:
        raise FileNotFoundError(
            "Slide Engine rules bundle not found. Run 'python -m slide_engine.devtools' or reinstall package."
        )
    return validate_rules_bundle(raw_bytes)


@cache
def _load_static_floors() -> Mapping[tuple[str, LayoutMode, str], tuple[int, bool]]:
    """Build cached (template_id, layout_mode, field_path) -> (rec_chars, is_heading) lookup."""
    return extract_static_floors(_load_rules_bundle_cached())


def get_slide_catalog() -> dict[str, Any]:
    """Return lightweight template catalog, common frame limits, and deck composition principles."""
    try:
        rules = _load_rules_bundle_cached()
    except Exception as exc:
        _code, err = format_engine_error(exc)
        return {**err, "status": "error"}
    dumped = rules.model_dump(mode="json", include=set(CATALOG_KEYS))
    payload: dict[str, Any] = {
        "status": "ok",
        **{key: dumped[key] for key in CATALOG_KEYS},
    }
    payload["workflow_hint"] = _SERVER_INSTRUCTIONS
    return payload


def get_template_contracts(template_ids: Sequence[str]) -> dict[str, Any]:
    """Return deck schema, rules, and payload contracts for 1..MAX_CONTRACT_TEMPLATES templates."""
    if (
        isinstance(template_ids, (str, bytes))
        or not isinstance(template_ids, Sequence)
        or not template_ids
    ):
        return {
            "status": "error",
            "event": "invalid_template_ids",
            "message": "Provide a non-empty sequence of template_id strings.",
        }
    non_str = [x for x in template_ids if not isinstance(x, str)]
    if non_str:
        return {
            "status": "error",
            "event": "invalid_template_ids",
            "message": "All template_ids must be strings.",
        }
    try:
        rules = _load_rules_bundle_cached()
    except Exception as exc:
        _code, err = format_engine_error(exc)
        return {**err, "status": "error"}
    all_templates = rules.templates
    unique_ids = list(dict.fromkeys(template_ids))
    unknown = [tid for tid in unique_ids if tid not in all_templates]
    if unknown:
        return {
            "status": "error",
            "event": "invalid_template_ids",
            "unknown_template_ids": unknown,
            "message": f"Unknown template_id(s): {', '.join(unknown)}.",
        }
    if len(unique_ids) > MAX_CONTRACT_TEMPLATES:
        return {
            "status": "error",
            "event": "too_many_templates",
            "max_templates": MAX_CONTRACT_TEMPLATES,
            "requested_count": len(unique_ids),
            "message": (
                f"Requested {len(unique_ids)} templates; maximum per call is {MAX_CONTRACT_TEMPLATES}. "
                "Select only the templates needed for the current deck."
            ),
        }
    ordered = sorted(unique_ids, key=natural_sort_key)
    selected = {tid: all_templates[tid].model_dump(mode="json") for tid in ordered}
    shared = rules.model_dump(mode="json", include={"deck_schema", "common_frame"})
    response: dict[str, Any] = {
        "status": "ok",
        "template_ids": ordered,
        "deck_schema": shared["deck_schema"],
        "common_frame": shared["common_frame"],
        "limits_note": _LIMITS_NOTE,
        "templates": selected,
    }
    if any(all_templates[tid].uses_chart_rules for tid in ordered):
        response["chart_prompt_rules"] = list(rules.chart_prompt_rules)
    return response


def _path_error(event: str, message: str, *, error_type: str | None = None) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "status": "error",
        "event": event,
        "rendered": False,
        "message": message,
    }
    if error_type is not None:
        payload["error_type"] = error_type
    return payload


def _resolve_output_path(
    output_path: str, allowed_root: Path
) -> tuple[Path | None, dict[str, Any] | None]:
    """Validate and resolve output_path within allowed_root, failing closed on traversal or I/O errors."""
    if not isinstance(output_path, str) or not output_path.strip() or "\x00" in output_path:
        return None, _path_error(
            "output_path_error", "output_path must be a non-empty .pptx file path."
        )
    raw = Path(output_path)
    if raw.drive and not raw.is_absolute():
        return None, _path_error("output_path_error", "Drive-relative output_path is not allowed.")
    try:
        base_dir = allowed_root.resolve()
        resolved = (base_dir / raw).resolve() if not raw.is_absolute() else raw.resolve()
        if not resolved.is_relative_to(base_dir):
            return None, _path_error(
                "output_path_error",
                f"output_path escapes allowed output directory ({base_dir}).",
            )
        if resolved.suffix.lower() != ".pptx":
            return None, _path_error(
                "output_path_error", "output_path must have a '.pptx' extension."
            )
        if resolved.exists() and resolved.is_dir():
            return None, _path_error(
                "output_path_error", "output_path must reference a file, not a directory."
            )
        if not resolved.parent.is_dir():
            return None, _path_error(
                "io_error", f"Output directory does not exist: {resolved.parent}"
            )
    except OSError as exc:
        return None, _path_error("io_error", str(exc), error_type=type(exc).__name__)
    return resolved, None


def _parse_deck_input(
    deck: dict[str, Any] | str,
) -> tuple[PresentationDeck | None, dict[str, Any] | None]:
    """Validate deck input directly via Pydantic V2 with bounded UTF-8 byte limits."""
    try:
        if isinstance(deck, str):
            if len(deck) > MAX_INPUT_BYTES or len(raw := deck.encode("utf-8")) > MAX_INPUT_BYTES:
                _code, payload = format_deck_load_error(
                    InputSizeError(
                        f"Input exceeds maximum allowed size of {MAX_INPUT_BYTES} bytes."
                    )
                )
                return None, {**payload, "status": "error", "rendered": False}
            return PresentationDeck.model_validate_json(raw), None
        return PresentationDeck.model_validate(deck), None
    except UnicodeEncodeError as exc:
        return None, {
            "status": "error",
            "event": "validation_error",
            "rendered": False,
            "errors": [{"type": "json_invalid", "loc": [], "msg": str(exc)}],
        }
    except Exception as exc:
        _code, payload = format_deck_load_error(exc)
        return None, {**payload, "status": "error", "rendered": False}


def _build_audit_report(
    deck: PresentationDeck,
    result: DeckAuditResult,
    static_floors: Mapping[tuple[str, LayoutMode, str], tuple[int, bool]],
    *,
    include_all_fields: bool,
) -> dict[str, Any]:
    """Build compact, actionable pre-flight audit report with triage buckets."""
    over_fields = [
        {**f.model_dump(), "over_by": round(f.used - f.rec_chars, 1)}
        for f in result.fields
        if f.status == "over"
    ]
    expansion = find_expansion_candidates(deck, result.fields, static_floors)
    report: dict[str, Any] = {
        "event": "deck_audit_and_render",
        "status": result.status,
        "total_slides": len(deck.slides),
        "total_fields": len(result.fields),
        "over_budget_count": result.over_budget_count,
        "lint_issue_count": result.lint_issue_count,
        "over_budget_fields": over_fields,
        "lint_issues": [issue.model_dump() for issue in result.lint_issues],
        "expansion_candidates": [c.model_dump() for c in expansion],
        "rendered": False,
    }
    if expansion:
        report["expansion_guidance"] = EXPANSION_GUIDANCE
    if include_all_fields:
        report["fields"] = [f.model_dump() for f in result.fields]
    return report


def _build_next_action(result: DeckAuditResult, *, gated_output: bool) -> str:
    """Build targeted remediation guidance matching actual Tier 2 findings."""
    actions: list[str] = []
    if result.over_budget_count > 0:
        actions.append("shorten over_budget_fields by at least over_by")
    if result.lint_issue_count > 0:
        actions.append("resolve lint_issues")
    body = " and ".join(actions)
    lead = f"{body[0].upper()}{body[1:]}, then retry."
    if gated_output:
        return (
            f"{lead} "
            "Set allow_tier2_warnings=true only if you intentionally want to render with Tier 2 warnings."
        )
    return lead


def audit_and_render(
    deck: dict[str, Any] | str,
    output_path: str | None = None,
    *,
    allow_tier2_warnings: bool = False,
    include_all_fields: bool = False,
    output_dir: Path | None = None,
) -> dict[str, Any]:
    """Validate, audit real-box capacities and Tier 2 lints, and conditionally render .pptx."""
    resolved_output: Path | None = None
    if output_path is not None:
        resolved_output, path_err = _resolve_output_path(
            output_path, output_dir if output_dir is not None else Path.cwd()
        )
        if path_err is not None:
            return path_err

    validated_deck, load_err = _parse_deck_input(deck)
    if load_err is not None:
        return load_err
    assert validated_deck is not None

    try:
        static_floors = _load_static_floors()
        result = audit_deck(validated_deck)
    except Exception as exc:
        _code, payload = format_engine_error(exc)
        return {**payload, "status": "error", "rendered": False}

    report = _build_audit_report(
        validated_deck, result, static_floors, include_all_fields=include_all_fields
    )
    if resolved_output is None:
        if not result.is_ok:
            report["next_action"] = _build_next_action(result, gated_output=False)
        return report
    if not result.is_ok and not allow_tier2_warnings:
        report["next_action"] = _build_next_action(result, gated_output=True)
        return report

    try:
        prs, summary = generate_presentation(validated_deck)
        pptx_bytes = serialize_presentation_bytes(prs)
    except Exception as exc:
        _code, payload = format_engine_error(exc)
        return {**payload, "status": "error", "rendered": False}

    try:
        with resolved_output.open("wb") as fh:
            fh.write(pptx_bytes)
    except OSError as exc:
        return _path_error("io_error", str(exc), error_type=type(exc).__name__)

    report["rendered"] = True
    report["output_path"] = str(resolved_output)
    report["rendered_slides"] = summary["rendered_slides"]
    report["duration_ms"] = summary["duration_ms"]
    return report


def _make_audit_and_render_tool(allowed_root: Path) -> Any:
    """Create a bound audit_and_render MCP tool callable scoped to allowed_root."""

    def audit_and_render_tool(
        deck: dict[str, Any] | str,
        output_path: str | None = None,
        allow_tier2_warnings: bool = False,
        include_all_fields: bool = False,
    ) -> dict[str, Any]:
        """Audit deck JSON against real-box capacities and Tier 2 lints, and render .pptx when ready."""
        return audit_and_render(
            deck,
            output_path=output_path,
            allow_tier2_warnings=allow_tier2_warnings,
            include_all_fields=include_all_fields,
            output_dir=allowed_root,
        )

    return audit_and_render_tool


def create_mcp_server(*, output_dir: Path | None = None) -> FastMCP:
    """Create and configure the official Slide Engine FastMCP server instance."""
    try:
        from mcp.server.fastmcp import FastMCP
        from mcp.types import ToolAnnotations
    except ImportError as exc:
        raise RuntimeError(
            "The optional 'mcp' package is required. Install with: pip install 'slide-engine[mcp]'."
        ) from exc

    allowed_root = (output_dir if output_dir is not None else Path.cwd()).resolve()
    if not allowed_root.is_dir():
        raise FileNotFoundError(f"Output directory does not exist: {allowed_root}")

    mcp = FastMCP(name="slide-engine", instructions=_SERVER_INSTRUCTIONS, log_level="ERROR")
    read_only_ann = ToolAnnotations(
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    )
    render_ann = ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=True,
        idempotentHint=True,
        openWorldHint=False,
    )

    mcp.tool(name="get_slide_catalog", annotations=read_only_ann)(get_slide_catalog)
    mcp.tool(name="get_template_contracts", annotations=read_only_ann)(get_template_contracts)
    mcp.tool(name="audit_and_render", annotations=render_ann)(
        _make_audit_and_render_tool(allowed_root)
    )
    return mcp


def _run_server_cli() -> int:
    parser = StrictArgumentParser(
        description="Slide Engine MCP Server - Official stdio server for AI agents"
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path.cwd(),
        help="Allowed root directory for rendered .pptx output files (defaults to current directory)",
    )
    try:
        args = parser.parse_args()
    except CliUsageError as exc:
        emit_stderr_json({"event": "cli_usage_error", "message": str(exc)})
        return 1

    try:
        output_dir = cast(Path, args.output_dir).resolve()
        if not output_dir.is_dir():
            emit_stderr_json(
                {
                    "event": "io_error",
                    "stage": "startup",
                    "message": f"Output directory does not exist: {output_dir}",
                }
            )
            return 3
    except OSError as exc:
        emit_stderr_json(
            {
                "event": "io_error",
                "stage": "startup",
                "error_type": type(exc).__name__,
                "message": str(exc),
            }
        )
        return 3

    try:
        _load_rules_bundle_cached()
        server = create_mcp_server(output_dir=output_dir)
    except Exception as exc:
        code, payload = format_engine_error(exc)
        emit_stderr_json(payload)
        return code

    try:
        server.run(transport="stdio")
    except OSError as exc:
        emit_stderr_json(
            {
                "event": "io_error",
                "stage": "runtime",
                "error_type": type(exc).__name__,
                "message": str(exc),
            }
        )
        return 3
    except Exception as exc:
        code, payload = format_engine_error(exc)
        emit_stderr_json(payload)
        return code
    return 0


def main() -> NoReturn:
    """Run the Slide Engine MCP stdio server and exit with standardized status code."""
    raise SystemExit(_run_server_cli())


if __name__ == "__main__":
    main()
