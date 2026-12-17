"""The contract every master data source implements (Excel, Snowflake, ...).

Services depend only on this interface. Which implementation is used is decided
by the factory from configuration, so switching sources needs no code change.
Master data is read-only for this app: the interface has no write methods.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from collections.abc import Iterable

from app.domain.models.master_data import Client, Consultant, Skill


class MasterDataSource(ABC):
    """Read-only access to clients and consultant profiles."""

    #: Short name used in logs and in the cache key prefix, e.g. "excel".
    name: str

    @abstractmethod
    async def get_skills(self) -> list[Skill]:
        """All skills in the source, ordered by name."""

    @abstractmethod
    async def get_clients(self, include_deleted: bool = False) -> list[Client]:
        """All clients, ordered by name."""

    @abstractmethod
    async def get_client(self, client_id: str) -> Client | None:
        """One client by its source ID, or None (deleted clients are returned too)."""

    @abstractmethod
    async def get_consultants(self, consultant_ids: Iterable[str]) -> list[Consultant]:
        """Consultants for the given source IDs, in the order asked. Unknown IDs are skipped."""

    @abstractmethod
    async def find_candidates(self, skills: Iterable[str]) -> list[Consultant]:
        """Active consultants who have at least one of the given skills (case-insensitive).

        This is the pre-filter of a match run. Scoring happens in the app, not here.
        """

    @abstractmethod
    async def get_data_version(self) -> str:
        """A token that changes whenever the source data changes. Used in cache keys."""
