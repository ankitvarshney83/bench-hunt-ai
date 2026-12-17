"""Placeholder for the Snowflake master data source.

It exists so the architecture shows where Snowflake plugs in. The real client
will implement MasterDataSource with its own Snowflake connection (named
columns, reused connection, skill pre-filter pushed into SQL). The Snowflake
connector is imported only inside this module, so the demo never installs it.
"""

from __future__ import annotations

from app.datasource.master_source_interface import MasterDataSource


class SnowflakeMasterSource(MasterDataSource):
    name = "snowflake"

    def __init__(self, **_settings: object) -> None:
        raise NotImplementedError(
            "The Snowflake master source is planned but not built yet. "
            "Set master_source to 'excel' in app_config."
        )

    # The abstract methods are intentionally not implemented yet.
    async def get_skills(self):  # pragma: no cover
        raise NotImplementedError

    async def get_clients(self, include_deleted: bool = False):  # pragma: no cover
        raise NotImplementedError

    async def get_client(self, client_id: str):  # pragma: no cover
        raise NotImplementedError

    async def get_consultants(self, consultant_ids):  # pragma: no cover
        raise NotImplementedError

    async def find_candidates(self, skills):  # pragma: no cover
        raise NotImplementedError

    async def get_data_version(self):  # pragma: no cover
        raise NotImplementedError
