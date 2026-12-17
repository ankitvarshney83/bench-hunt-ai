"""Errors raised by master data sources."""

from __future__ import annotations


class MasterDataError(Exception):
    """The master data could not be read or failed validation."""

    def __init__(self, message: str, problems: list[str] | None = None) -> None:
        self.problems = problems or []
        detail = message
        if self.problems:
            shown = self.problems[:10]
            more = len(self.problems) - len(shown)
            detail += "\n  - " + "\n  - ".join(shown)
            if more:
                detail += f"\n  ... and {more} more"
        super().__init__(detail)


class UnknownMasterSourceError(ValueError):
    """The configured master source name has no implementation."""
