"""Tests for the master data layer: generator, Excel source and factory."""

from __future__ import annotations

import os
import shutil
from pathlib import Path

import pytest
from openpyxl import load_workbook

from app.datasource.errors import MasterDataError, UnknownMasterSourceError
from app.datasource.excel_master_source import ExcelMasterSource
from app.datasource.master_source_factory import DEFAULT_EXCEL_PATH, create_master_source
from scripts.generate_master_excel import build_data, write_workbook


@pytest.fixture(scope="session")
def generated(tmp_path_factory: pytest.TempPathFactory) -> Path:
    path = tmp_path_factory.mktemp("master") / "master_data.xlsx"
    write_workbook(build_data(), path)
    return path


@pytest.fixture()
def workbook_copy(generated: Path, tmp_path: Path) -> Path:
    path = tmp_path / "master_data.xlsx"
    shutil.copy(generated, path)
    return path


def _edit(path: Path, sheet: str, cell: str, value: object) -> None:
    wb = load_workbook(path)
    wb[sheet][cell] = value
    wb.save(path)
    # Make sure the file looks changed even on filesystems with coarse timestamps.
    st = path.stat()
    os.utime(path, ns=(st.st_atime_ns, st.st_mtime_ns + 1_000_000_000))


# ---- generator ----------------------------------------------------------------

def test_generator_is_deterministic() -> None:
    assert build_data(seed=7) == build_data(seed=7)
    assert build_data(seed=7) != build_data(seed=8)


def test_generator_counts_and_demo_safety() -> None:
    data = build_data()
    assert len(data["clients"]) - 1 == 40
    assert len(data["consultants"]) - 1 == 400
    header = data["consultants"][0]
    email_i, phone_i = header.index("email"), header.index("phone")
    for row in data["consultants"][1:]:
        assert row[email_i].endswith("@example.com")
        assert "555-01" in row[phone_i]


# ---- Excel source -------------------------------------------------------------

async def test_loads_and_hides_deleted(generated: Path) -> None:
    source = ExcelMasterSource(generated)
    all_clients = await source.get_clients(include_deleted=True)
    active = await source.get_clients()
    assert len(all_clients) == 40
    assert all(not c.is_deleted for c in active)
    assert all(c.tech_stack for c in all_clients)
    assert len(await source.get_skills()) >= 40


async def test_find_candidates_prefilter(generated: Path) -> None:
    source = ExcelMasterSource(generated)
    wanted = {"snowflake", "airflow"}
    found = await source.find_candidates(["Snowflake", "AIRFLOW"])
    assert found, "expected some data engineers"
    for consultant in found:
        assert not consultant.is_deleted
        assert wanted & {s.lower() for s in consultant.skill_names}
    assert await source.find_candidates(["No Such Skill"]) == []


async def test_get_consultants_keeps_order_and_skips_unknown(generated: Path) -> None:
    source = ExcelMasterSource(generated)
    result = await source.get_consultants(["CN-2005", "CN-9999", "CN-2001"])
    assert [c.consultant_id for c in result] == ["CN-2005", "CN-2001"]


async def test_data_version_stable_then_changes_on_edit(workbook_copy: Path) -> None:
    source = ExcelMasterSource(workbook_copy)
    v1 = await source.get_data_version()
    assert v1 == await source.get_data_version()
    assert v1 == await ExcelMasterSource(workbook_copy).get_data_version()

    _edit(workbook_copy, "consultants", "H2", 99)  # expected_rate of the first consultant
    v2 = await source.get_data_version()
    assert v2 != v1
    assert (await source.get_consultants(["CN-2001"]))[0].expected_rate == 99


async def test_invalid_row_reports_sheet_and_row(workbook_copy: Path) -> None:
    _edit(workbook_copy, "consultants", "J3", "Freelancer")  # pool must be Bench / Talent pool
    with pytest.raises(MasterDataError) as info:
        await ExcelMasterSource(workbook_copy).get_clients()
    assert "consultants row 3" in str(info.value)


async def test_unknown_skill_is_rejected(workbook_copy: Path) -> None:
    _edit(workbook_copy, "consultant_skills", "B2", "Cobol 2099")
    with pytest.raises(MasterDataError) as info:
        await ExcelMasterSource(workbook_copy).get_skills()
    assert "unknown skill 'Cobol 2099'" in str(info.value)


async def test_missing_sheet_is_reported(workbook_copy: Path) -> None:
    wb = load_workbook(workbook_copy)
    del wb["clients"]
    wb.save(workbook_copy)
    with pytest.raises(MasterDataError) as info:
        await ExcelMasterSource(workbook_copy).get_skills()
    assert "sheet 'clients' is missing" in str(info.value)


async def test_missing_file() -> None:
    with pytest.raises(MasterDataError):
        await ExcelMasterSource("does-not-exist.xlsx").get_skills()


# ---- factory ------------------------------------------------------------------

async def test_factory_builds_excel_source(generated: Path) -> None:
    source = create_master_source("Excel", excel_path=generated)
    assert isinstance(source, ExcelMasterSource)
    assert len(await source.get_clients(include_deleted=True)) == 40


def test_factory_default_path_points_at_repo_file() -> None:
    assert DEFAULT_EXCEL_PATH.parts[-3:] == ("data", "master", "master_data.xlsx")


def test_factory_snowflake_is_a_clear_placeholder() -> None:
    with pytest.raises(NotImplementedError, match="planned"):
        create_master_source("snowflake")


def test_factory_rejects_unknown_source() -> None:
    with pytest.raises(UnknownMasterSourceError, match="Supported: excel, snowflake"):
        create_master_source("oracle")


async def test_committed_workbook_is_valid() -> None:
    """The workbook shipped in the repo must always load."""
    if not DEFAULT_EXCEL_PATH.exists():
        pytest.skip("generate it with: python -m scripts.generate_master_excel")
    assert await ExcelMasterSource(DEFAULT_EXCEL_PATH).get_skills()
