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
from typing import TYPE_CHECKING

from pydantic import ValidationError

from slide_engine.controller import MasterAssetError, generate_presentation
from slide_engine.models import PresentationDeck

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType


def _load_deck(input_file: str | None) -> PresentationDeck:
    """Read and validate the PresentationDeck from file or stdin."""
    try:
        raw_bytes = Path(input_file).read_bytes() if input_file else sys.stdin.buffer.read()
    except OSError as exc:
        sys.stderr.write(f"Input I/O Error: {exc}\n")
        sys.exit(3)
    try:
        return PresentationDeck.model_validate_json(raw_bytes)
    except ValidationError as exc:
        sys.stderr.write(f"Schema Validation Error: {exc}\n")
        sys.exit(1)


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
    except Exception as exc:
        sys.stderr.write(f"Output I/O Error: {exc}\n")
        sys.exit(3)


def main() -> None:
    """Execute slide-engine CLI pipeline."""
    parser = argparse.ArgumentParser(
        description="Slide Engine - Production automated PowerPoint generation CLI",
    )
    parser.add_argument(
        "-i",
        "--input",
        dest="input_file",
        help="Path to input JSON specification file (defaults to STDIN)",
    )
    parser.add_argument(
        "-o",
        "--output",
        dest="output_file",
        help="Path to output .pptx file (defaults to STDOUT)",
    )

    args = parser.parse_args()

    # 1. Read input JSON payload
    deck = _load_deck(args.input_file)

    # 2. Generate presentation
    try:
        prs, summary = generate_presentation(deck)
    except MasterAssetError as exc:
        sys.stderr.write(f"Master Asset I/O Error: {exc}\n")
        sys.exit(3)
    except Exception as exc:
        sys.stderr.write(f"Fatal Engine Failure: {exc}\n")
        sys.exit(2)

    # Emit telemetry to STDERR conforming to Observability rules
    sys.stderr.write(json.dumps(summary) + "\n")
    sys.stderr.flush()

    # 3. Output PowerPoint binary
    _save_presentation(prs, args.output_file)
    sys.exit(0)


if __name__ == "__main__":
    main()
