"""Shared Layer-4 CLI argument parsing, stderr JSON telemetry, and exit-code mapping."""

from __future__ import annotations

import argparse
import json
import sys
import traceback
from collections.abc import Mapping
from typing import Any, NoReturn, override

from pydantic import ValidationError

from slide_engine.controller import InputSizeError

__all__ = [
    "CliUsageError",
    "StrictArgumentParser",
    "emit_stderr_json",
    "format_deck_load_error",
    "format_engine_error",
    "format_io_error",
]


class CliUsageError(Exception):
    """Raised when CLI arguments fail parsing so usage errors map to exit code 1."""


class StrictArgumentParser(argparse.ArgumentParser):
    """ArgumentParser subclass routing parse errors to CliUsageError instead of exit code 2."""

    @override
    def error(self, message: str) -> NoReturn:
        raise CliUsageError(message)


def emit_stderr_json(payload: Mapping[str, Any]) -> None:
    """Emit a single-line JSON telemetry event to stderr."""
    sys.stderr.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.stderr.flush()


def format_engine_error(exc: Exception, *, include_traceback: bool = False) -> dict[str, Any]:
    """Build a JSON telemetry payload for an unexpected engine exception."""
    notes = getattr(exc, "__notes__", ())
    message = f"{'; '.join(notes)}: {exc}" if notes else str(exc)
    payload: dict[str, Any] = {
        "event": "fatal_engine_error",
        "error_type": type(exc).__name__,
        "message": message,
    }
    if include_traceback:
        payload["traceback"] = "".join(traceback.format_exception(exc))
    return payload


def format_io_error(exc: OSError, *, stage: str) -> dict[str, Any]:
    """Build an io_error JSON telemetry payload for the given I/O stage."""
    return {
        "event": "io_error",
        "stage": stage,
        "error_type": type(exc).__name__,
        "message": str(exc),
    }


def format_deck_load_error(
    exc: Exception, *, include_traceback: bool = False
) -> tuple[int, dict[str, Any]]:
    """Map deck loading/validation exceptions to exit codes 1/2/3 and JSON telemetry."""
    if isinstance(exc, OSError):
        return 3, format_io_error(exc, stage="input")
    if isinstance(exc, InputSizeError):
        return 1, {"event": "input_size_error", "max_bytes": exc.max_bytes, "message": str(exc)}
    if isinstance(exc, ValidationError):
        return 1, {
            "event": "validation_error",
            "errors": exc.errors(include_url=False, include_context=False, include_input=False),
        }
    return 2, format_engine_error(exc, include_traceback=include_traceback)
