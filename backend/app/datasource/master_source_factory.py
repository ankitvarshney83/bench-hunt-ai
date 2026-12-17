"""Builds the master data source chosen in configuration.

The source name comes from app_config.master_source (for example "excel" or
"snowflake"). Each source has its own builder, and heavy SDKs are imported only
inside the builder of the source that needs them. Adding a source means adding
one class and one entry here; nothing above the factory changes.
"""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from typing import Any

from app.datasource.errors import UnknownMasterSourceError
from app.datasource.master_source_interface import MasterDataSource

DEFAULT_EXCEL_PATH = Path(__file__).resolve().parents[2] / "data" / "master" / "master_data.xlsx"


def _build_excel(options: dict[str, Any]) -> MasterDataSource:
    from app.datasource.excel_master_source import ExcelMasterSource

    return ExcelMasterSource(options.get("excel_path") or DEFAULT_EXCEL_PATH)


def _build_snowflake(options: dict[str, Any]) -> MasterDataSource:
    from app.datasource.snowflake_master_source import SnowflakeMasterSource  # lazy: heavy SDK later

    return SnowflakeMasterSource(**options)


_BUILDERS: dict[str, Callable[[dict[str, Any]], MasterDataSource]] = {
    "excel": _build_excel,
    "snowflake": _build_snowflake,
}

SUPPORTED_SOURCES: tuple[str, ...] = tuple(_BUILDERS)


def create_master_source(source_name: str, **options: Any) -> MasterDataSource:
    """Return the master data source for `source_name` (case-insensitive).

    Raises UnknownMasterSourceError for a name with no implementation.
    """
    key = (source_name or "").strip().lower()
    builder = _BUILDERS.get(key)
    if builder is None:
        raise UnknownMasterSourceError(
            f"Unknown master_source {source_name!r}. Supported: {', '.join(SUPPORTED_SOURCES)}"
        )
    return builder(options)
