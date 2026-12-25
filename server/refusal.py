"""The one exception a module raises to refuse something the agent asked for."""
from __future__ import annotations


class Refused(Exception):
    """A refusal; ``reason`` is a sentence or two for the assistant: what was wrong and what to do."""

    def __init__(self, reason: str) -> None:
        super().__init__(reason)
        self.reason = reason
