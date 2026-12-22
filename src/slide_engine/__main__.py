"""Command Line Interface entry point for Slide Engine.

Handles standard input/output streaming, arguments parsing,
and proper operating system exit codes (0: Success, 1: Validation Error, 2: Engine Failure, 3: I/O Error).
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import TYPE_CHECKING, NoReturn

from slide_engine.controller import (
    CliUsageError,
    PresentationDeck,
    StrictArgumentParser,
    emit_stderr_json,
    format_deck_load_error,
    format_engine_error,
    generate_presentation,
    load_deck_bounded,
    serialize_presentation_bytes,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

__all__ = ["main"]


def _parse_args() -> argparse.Namespace:
    """Parse CLI arguments using strict error routing."""
    parser = StrictArgumentParser(
        description="Slide Engine - Production automated PowerPoint generation CLI"
    )
    parser.add_argument(
        "-i",
        "--input",
        dest="input_file",
        type=Path,
        help="Input JSON file path (defaults to STDIN)",
    )
    parser.add_argument(
        "-o",
        "--output",
        dest="output_file",
        type=Path,
        help="Output .pptx file path (defaults to STDOUT)",
    )
    return parser.parse_args()


def _load_deck(input_file: Path | None) -> PresentationDeck:
    """Read bounded bytes and validate the PresentationDeck from file or stdin."""
    return load_deck_bounded(input_file if input_file is not None else sys.stdin.buffer)


def _save_presentation(prs: PresentationType, output_file: Path | None) -> None:
    """Save the Presentation to a file or stream to stdout buffer."""
    pptx_bytes = serialize_presentation_bytes(prs)
    if output_file is not None:
        with output_file.open("wb") as fh:
            fh.write(pptx_bytes)
        return
    sys.stdout.buffer.write(pptx_bytes)
    sys.stdout.buffer.flush()


def _run() -> int:
    """Run CLI pipeline and return deterministic exit code with single-line JSON telemetry."""
    try:
        args = _parse_args()
    except CliUsageError as exc:
        emit_stderr_json({"event": "cli_usage_error", "message": str(exc)})
        return 1

    try:
        deck = _load_deck(args.input_file)
    except Exception as exc:
        code, payload = format_deck_load_error(exc, include_stage=True, include_traceback=True)
        emit_stderr_json(payload)
        return code

    try:
        prs, summary = generate_presentation(deck)
    except Exception as exc:
        code, payload = format_engine_error(exc, include_traceback=True)
        emit_stderr_json(payload)
        return code

    try:
        _save_presentation(prs, args.output_file)
    except OSError as exc:
        emit_stderr_json(
            {
                "event": "io_error",
                "stage": "output",
                "error_type": type(exc).__name__,
                "message": str(exc),
            }
        )
        return 3
    except Exception as exc:
        code, payload = format_engine_error(exc, include_traceback=True)
        emit_stderr_json(payload)
        return code

    emit_stderr_json(summary)
    return 0


def main() -> NoReturn:
    """Execute slide-engine CLI pipeline and exit with standardized status code."""
    raise SystemExit(_run())


if __name__ == "__main__":
    main()
