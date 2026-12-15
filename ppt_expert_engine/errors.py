"""Structured Fail-Closed errors for DSH PPT Expert."""

from __future__ import annotations
from typing import Any


class EngineError(Exception):
    """Deterministic engine error with machine-readable error_code."""

    def __init__(self, code: str, message: str, detail: dict[str, Any] | None = None) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.detail = detail or {}

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "ok": False,
            "error_code": self.code,
            "message": self.message,
        }
        if self.detail:
            payload["detail"] = self.detail
        return payload
