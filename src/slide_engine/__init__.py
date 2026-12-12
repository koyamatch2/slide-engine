"""Slide Engine package.

Production-grade automated PowerPoint generation engine separating build-time
rule calculation and runtime deterministic rendering based on Python 3.12 and Pydantic V2.
"""

from slide_engine.audit import (
    DeckAuditResult,
    FieldCapacity,
    LintIssue,
    audit_deck,
    text_width_em,
)
from slide_engine.controller import (
    DeckGenerationSummary,
    InputSizeError,
    PresentationDeck,
    SlideDefinition,
    generate_presentation,
    load_deck_bounded,
)

__all__ = [
    "DeckAuditResult",
    "DeckGenerationSummary",
    "FieldCapacity",
    "InputSizeError",
    "LintIssue",
    "PresentationDeck",
    "SlideDefinition",
    "audit_deck",
    "generate_presentation",
    "load_deck_bounded",
    "text_width_em",
]
