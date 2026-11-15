"""Command Line Interface entry point for Slide Engine.

Handles standard input/output streaming, arguments parsing,
and proper operating system exit codes (0: Success, 1: Validation Error, 2: Engine Failure, 3: I/O Error).
"""

from __future__ import annotations

import argparse
import io
import json
import sys
from pathlib import Path
from typing import TYPE_CHECKING, Final

from pydantic import ValidationError

from slide_engine.controller import MasterAssetError, generate_presentation
from slide_engine.models import PresentationDeck

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

__all__ = ["main"]

_EXIT_SUCCESS: Final[int] = 0
_EXIT_VALIDATION_ERROR: Final[int] = 1
_EXIT_ENGINE_ERROR: Final[int] = 2
_EXIT_IO_ERROR: Final[int] = 3


def _load_deck(input_file: str | None) -> PresentationDeck:
    """Read and validate the PresentationDeck from file or stdin."""
    try:
        raw_bytes = Path(input_file).read_bytes() if input_file else sys.stdin.buffer.read()
    except OSError as exc:
        sys.stderr.write(f"Input I/O Error: {exc}\n")
        sys.exit(_EXIT_IO_ERROR)
    try:
        return PresentationDeck.model_validate_json(raw_bytes)
    except ValidationError as exc:
        sys.stderr.write(f"Schema Validation Error: {exc}\n")
        sys.exit(_EXIT_VALIDATION_ERROR)


def _save_presentation(prs: PresentationType, output_file: str | None) -> None:
    """Save the Presentation to a file or stream to stdout buffer."""
    try:
        if output_file:
            prs.save(output_file)
        else:
            buffer = io.BytesIO()
            prs.save(buffer)
            buffer.seek(0)
            sys.stdout.buffer.write(buffer.read())
            sys.stdout.buffer.flush()
    except OSError as exc:
        sys.stderr.write(f"Output I/O Error: {exc}\n")
        sys.exit(_EXIT_IO_ERROR)


def main() -> None:
    """Execute slide-engine CLI pipeline."""
    parser = argparse.ArgumentParser(
        description="Slide Engine - Production automated PowerPoint generation CLI"
    )
    for flags, dest, help_text in (
        (("-i", "--input"), "input_file", "Input JSON file path (defaults to STDIN)"),
        (("-o", "--output"), "output_file", "Output .pptx file path (defaults to STDOUT)"),
    ):
        parser.add_argument(*flags, dest=dest, help=help_text)
    args = parser.parse_args()
    deck = _load_deck(args.input_file)

    try:
        prs, summary = generate_presentation(deck)
    except MasterAssetError as exc:
        sys.stderr.write(f"Master Asset I/O Error: {exc}\n")
        sys.exit(_EXIT_IO_ERROR)
    except Exception as exc:
        sys.stderr.write(f"Fatal Engine Failure: {exc}\n")
        sys.exit(_EXIT_ENGINE_ERROR)

    sys.stderr.write(json.dumps(summary) + "\n")
    sys.stderr.flush()
    _save_presentation(prs, args.output_file)
    sys.exit(_EXIT_SUCCESS)


if __name__ == "__main__":
    main()
