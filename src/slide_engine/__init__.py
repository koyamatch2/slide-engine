"""Slide Engine package.

Production-grade automated PowerPoint generation engine separating build-time
rule calculation and runtime deterministic rendering based on Python 3.12 and Pydantic V2.
"""

from slide_engine.controller import generate_presentation
from slide_engine.models import PresentationDeck

__all__ = ["generate_presentation", "PresentationDeck"]
