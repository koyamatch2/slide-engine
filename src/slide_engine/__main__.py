"""Command Line Interface entry point for Slide Engine.

Handles standard input/output streaming, arguments parsing,
and proper operating system exit codes (0: Success, 1: Validation Error, 2: Engine Failure, 3: I/O Error).
"""

from __future__ import annotations

import argparse
import io
import json
import sys
import traceback
from enum import IntEnum
from pathlib import Path
from typing import TYPE_CHECKING, NoReturn

from pydantic import ValidationError

from slide_engine.controller import PresentationDeck, generate_presentation

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

__all__ = ["main"]


class _ExitCode(IntEnum):
    SUCCESS = 0
    VALIDATION_ERROR = 1
    ENGINE_ERROR = 2
    IO_ERROR = 3


def _load_deck(input_file: Path | None) -> PresentationDeck:
    """Read and validate the PresentationDeck from file or stdin."""
    raw_bytes = input_file.read_bytes() if input_file is not None else sys.stdin.buffer.read()
    return PresentationDeck.model_validate_json(raw_bytes)


def _save_presentation(prs: PresentationType, output_file: Path | None) -> None:
    """Save the Presentation to a file or stream to stdout buffer."""
    if output_file is not None:
        with output_file.open("wb") as fh:
            prs.save(fh)
        return
    buffer = io.BytesIO()
    prs.save(buffer)
    sys.stdout.buffer.write(buffer.getvalue())
    sys.stdout.buffer.flush()


def _emit_fatal_engine_error(exc: Exception) -> _ExitCode:
    """Emit single-line JSON error telemetry with traceback to stderr and return ENGINE_ERROR."""
    error_payload = {
        "event": "fatal_engine_error",
        "error_type": type(exc).__name__,
        "message": str(exc),
        "traceback": traceback.format_exc(),
    }
    sys.stderr.write(json.dumps(error_payload, ensure_ascii=False) + "\n")
    sys.stderr.flush()
    return _ExitCode.ENGINE_ERROR


def _run() -> _ExitCode:
    """Run CLI pipeline and return deterministic exit code without premature telemetry."""
    parser = argparse.ArgumentParser(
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
    args = parser.parse_args()

    try:
        deck = _load_deck(args.input_file)
    except OSError as exc:
        sys.stderr.write(f"Input I/O Error: {exc}\n")
        return _ExitCode.IO_ERROR
    except ValidationError as exc:
        sys.stderr.write(f"Schema Validation Error: {exc}\n")
        return _ExitCode.VALIDATION_ERROR
    except Exception as exc:
        return _emit_fatal_engine_error(exc)

    try:
        prs, summary = generate_presentation(deck)
    except Exception as exc:
        return _emit_fatal_engine_error(exc)

    try:
        _save_presentation(prs, args.output_file)
    except OSError as exc:
        sys.stderr.write(f"Output I/O Error: {exc}\n")
        return _ExitCode.IO_ERROR
    except Exception as exc:
        return _emit_fatal_engine_error(exc)

    sys.stderr.write(json.dumps(summary) + "\n")
    sys.stderr.flush()
    return _ExitCode.SUCCESS


def main() -> NoReturn:
    """Execute slide-engine CLI pipeline and exit with standardized status code."""
    raise SystemExit(_run())


if __name__ == "__main__":
    main()
