"""Structured error types with actionable hints."""

from __future__ import annotations

from typing import Any


class SlideGenError(Exception):
    """Base error with optional hint and structured details."""

    def __init__(
        self,
        message: str,
        *,
        hint: str | None = None,
        code: str = "error",
        details: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(message)
        self.message = message
        self.hint = hint
        self.code = code
        self.details = details or {}

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"error": self.message, "code": self.code}
        if self.hint:
            out["hint"] = self.hint
        if self.details:
            out["details"] = self.details
        return out


class DeckNotFoundError(SlideGenError):
    def __init__(self, deck_id: str) -> None:
        super().__init__(
            f"Presentation '{deck_id}' is not open.",
            hint="Call ppt_create_presentation or ppt_open_presentation first, or check ppt_list_presentations.",
            code="deck_not_found",
        )


class SlideIndexError(SlideGenError):
    def __init__(self, slide_index: int, total: int) -> None:
        super().__init__(
            f"Slide index {slide_index} is out of range (1..{total}).",
            hint="Slide indices are 1-based.",
            code="slide_index_out_of_range",
        )


class ShapeNotFoundError(SlideGenError):
    def __init__(self, identifier: str, slide_index: int) -> None:
        super().__init__(
            f"Shape '{identifier}' not found on slide {slide_index}.",
            hint="Call ppt_list_shapes to inspect available shape names and IDs.",
            code="shape_not_found",
        )


class ValidationError(SlideGenError):
    def __init__(self, message: str, *, hint: str | None = None) -> None:
        super().__init__(message, hint=hint, code="validation_error")
