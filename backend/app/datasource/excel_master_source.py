"""Master data source backed by an Excel workbook (the demo's "external system").

The workbook has one sheet per table: skills, clients, client_tech_stack,
client_past_placements, consultants and consultant_skills. Every row is validated
into the app's Pydantic models; any bad row stops the load with a clear message
naming the sheet and row.

The file is read once and kept in memory with a skill index, so the candidate
pre-filter is fast. It is re-read automatically when the file changes on disk.
The data version is a hash of the parsed content, so it changes only when the
data itself changes, not when the file is merely saved again.
"""

from __future__ import annotations

import hashlib
import json
import os
from collections import defaultdict
from collections.abc import Iterable
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from pydantic import ValidationError

from app.datasource.errors import MasterDataError
from app.datasource.master_source_interface import MasterDataSource
from app.domain.models.master_data import (
    Client,
    Consultant,
    ConsultantSkill,
    PastPlacement,
    Skill,
)

# Columns each sheet must have. Extra columns are ignored.
REQUIRED_COLUMNS: dict[str, tuple[str, ...]] = {
    "skills": ("skill_id", "name", "category"),
    "clients": (
        "client_id", "name", "industry", "city", "state", "relationship",
        "data_confidence", "is_deleted", "updated_at",
    ),
    "client_tech_stack": ("client_id", "skill"),
    "client_past_placements": ("client_id", "role_title", "placed_on"),
    "consultants": (
        "consultant_id", "full_name", "title", "total_years", "city", "state",
        "open_to_remote", "expected_rate", "available_from", "pool",
        "work_authorization", "email", "phone", "data_confidence", "is_deleted",
        "updated_at",
    ),
    "consultant_skills": ("consultant_id", "skill", "years", "is_primary"),
}


@dataclass(frozen=True)
class _Snapshot:
    skills: dict[str, Skill]                 # lower-case name -> skill
    clients: dict[str, Client]               # client_id -> client
    consultants: dict[str, Consultant]       # consultant_id -> consultant
    skill_index: dict[str, frozenset[str]]   # lower-case skill -> active consultant ids
    data_version: str


class ExcelMasterSource(MasterDataSource):
    name = "excel"

    def __init__(self, path: str | os.PathLike[str]) -> None:
        self._path = Path(path)
        self._snapshot: _Snapshot | None = None
        self._file_stamp: tuple[int, int] | None = None

    # ---- MasterDataSource -------------------------------------------------

    async def get_skills(self) -> list[Skill]:
        snap = self._current()
        return sorted(snap.skills.values(), key=lambda s: s.name.lower())

    async def get_clients(self, include_deleted: bool = False) -> list[Client]:
        snap = self._current()
        clients = (c for c in snap.clients.values() if include_deleted or not c.is_deleted)
        return sorted(clients, key=lambda c: c.name.lower())

    async def get_client(self, client_id: str) -> Client | None:
        return self._current().clients.get(client_id)

    async def get_consultants(self, consultant_ids: Iterable[str]) -> list[Consultant]:
        snap = self._current()
        return [snap.consultants[i] for i in consultant_ids if i in snap.consultants]

    async def find_candidates(self, skills: Iterable[str]) -> list[Consultant]:
        snap = self._current()
        ids: set[str] = set()
        for skill in skills:
            ids |= snap.skill_index.get(skill.strip().lower(), frozenset())
        return [snap.consultants[i] for i in sorted(ids)]

    async def get_data_version(self) -> str:
        return self._current().data_version

    # ---- loading ----------------------------------------------------------

    def _current(self) -> _Snapshot:
        try:
            stat = self._path.stat()
        except FileNotFoundError as exc:
            raise MasterDataError(f"Master data file not found: {self._path}") from exc
        stamp = (stat.st_mtime_ns, stat.st_size)
        if self._snapshot is None or stamp != self._file_stamp:
            self._snapshot = self._load()
            self._file_stamp = stamp
        return self._snapshot

    def _load(self) -> _Snapshot:
        try:
            workbook = load_workbook(self._path, read_only=True, data_only=True)
        except Exception as exc:  # openpyxl raises several types for bad files
            raise MasterDataError(f"Could not open master data file {self._path}: {exc}") from exc

        problems: list[str] = []
        try:
            sheets = {name: _read_sheet(workbook, name, cols, problems)
                      for name, cols in REQUIRED_COLUMNS.items()}
        finally:
            workbook.close()
        if problems:
            raise MasterDataError("Master data file is missing sheets or columns", problems)

        skills = _parse_skills(sheets["skills"], problems)
        tech_stack = _group(sheets["client_tech_stack"], "client_id", "skill")
        placements = _group_rows(sheets["client_past_placements"], "client_id")
        clients = _parse_clients(sheets["clients"], tech_stack, placements, skills, problems)
        consultant_skills = _group_rows(sheets["consultant_skills"], "consultant_id")
        consultants = _parse_consultants(sheets["consultants"], consultant_skills, skills, problems)

        for row_no, row in sheets["client_tech_stack"]:
            if str(row["client_id"]).strip() not in clients:
                problems.append(f"client_tech_stack row {row_no}: unknown client_id {row['client_id']!r}")
        for row_no, row in sheets["client_past_placements"]:
            if str(row["client_id"]).strip() not in clients:
                problems.append(f"client_past_placements row {row_no}: unknown client_id {row['client_id']!r}")
        for row_no, row in sheets["consultant_skills"]:
            if str(row["consultant_id"]).strip() not in consultants:
                problems.append(f"consultant_skills row {row_no}: unknown consultant_id {row['consultant_id']!r}")

        if problems:
            raise MasterDataError(f"Master data file {self._path.name} has invalid rows", problems)

        index: dict[str, set[str]] = defaultdict(set)
        for consultant in consultants.values():
            if not consultant.is_deleted:
                for skill in consultant.skills:
                    index[skill.name.lower()].add(consultant.consultant_id)

        return _Snapshot(
            skills=skills,
            clients=clients,
            consultants=consultants,
            skill_index={k: frozenset(v) for k, v in index.items()},
            data_version=_content_hash(skills, clients, consultants),
        )


# ---- helpers ---------------------------------------------------------------

Row = tuple[int, dict[str, Any]]  # (Excel row number, values by column name)


def _read_sheet(workbook: Any, name: str, required: tuple[str, ...], problems: list[str]) -> list[Row]:
    if name not in workbook.sheetnames:
        problems.append(f"sheet {name!r} is missing")
        return []
    rows = workbook[name].iter_rows(values_only=True)
    header_raw = next(rows, None)
    if header_raw is None:
        problems.append(f"sheet {name!r} is empty")
        return []
    header = [str(h).strip() if h is not None else "" for h in header_raw]
    missing = [c for c in required if c not in header]
    if missing:
        problems.append(f"sheet {name!r} is missing columns: {', '.join(missing)}")
        return []
    out: list[Row] = []
    for row_no, values in enumerate(rows, start=2):
        if values is None or all(v is None or str(v).strip() == "" for v in values):
            continue  # blank line
        out.append((row_no, {h: values[i] if i < len(values) else None for i, h in enumerate(header) if h}))
    return out


def _bool(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    text = str(value).strip().lower()
    if text in {"true", "yes", "y", "1"}:
        return True
    if text in {"false", "no", "n", "0", ""}:
        return False
    raise ValueError(f"expected TRUE/FALSE, got {value!r}")


def _date(value: Any) -> Any:
    return value.date() if isinstance(value, datetime) else value


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _group(rows: list[Row], key: str, value: str) -> dict[str, list[str]]:
    grouped: dict[str, list[str]] = defaultdict(list)
    for _, row in rows:
        grouped[_text(row[key])].append(_text(row[value]))
    return grouped


def _group_rows(rows: list[Row], key: str) -> dict[str, list[Row]]:
    grouped: dict[str, list[Row]] = defaultdict(list)
    for row_no, row in rows:
        grouped[_text(row[key])].append((row_no, row))
    return grouped


def _fmt(exc: Exception) -> str:
    if isinstance(exc, ValidationError):
        return "; ".join(
            f"{'.'.join(str(p) for p in e['loc']) or 'value'}: {e['msg']}" for e in exc.errors()
        )
    return str(exc)


def _parse_skills(rows: list[Row], problems: list[str]) -> dict[str, Skill]:
    skills: dict[str, Skill] = {}
    for row_no, row in rows:
        try:
            skill = Skill(skill_id=row["skill_id"], name=_text(row["name"]), category=_text(row["category"]))
        except (ValidationError, ValueError) as exc:
            problems.append(f"skills row {row_no}: {_fmt(exc)}")
            continue
        if skill.name.lower() in skills:
            problems.append(f"skills row {row_no}: duplicate skill {skill.name!r}")
            continue
        skills[skill.name.lower()] = skill
    return skills


def _canonical_skill(name: str, skills: dict[str, Skill], where: str, problems: list[str]) -> str | None:
    skill = skills.get(name.lower())
    if skill is None:
        problems.append(f"{where}: unknown skill {name!r}")
        return None
    return skill.name


def _parse_clients(
    rows: list[Row],
    tech_stack: dict[str, list[str]],
    placements: dict[str, list[Row]],
    skills: dict[str, Skill],
    problems: list[str],
) -> dict[str, Client]:
    clients: dict[str, Client] = {}
    for row_no, row in rows:
        client_id = _text(row["client_id"])
        stack = [s for s in (
            _canonical_skill(n, skills, f"client_tech_stack for {client_id}", problems)
            for n in tech_stack.get(client_id, [])) if s]
        past: list[PastPlacement] = []
        for p_no, p_row in placements.get(client_id, []):
            try:
                past.append(PastPlacement(role_title=_text(p_row["role_title"]), placed_on=_date(p_row["placed_on"])))
            except (ValidationError, ValueError) as exc:
                problems.append(f"client_past_placements row {p_no}: {_fmt(exc)}")
        try:
            client = Client(
                client_id=client_id,
                name=_text(row["name"]),
                industry=_text(row["industry"]),
                city=_text(row["city"]),
                state=_text(row["state"]),
                relationship=_text(row["relationship"]),
                data_confidence=row["data_confidence"],
                is_deleted=_bool(row["is_deleted"]),
                updated_at=row["updated_at"],
                tech_stack=tuple(stack),
                past_placements=tuple(sorted(past, key=lambda p: p.placed_on, reverse=True)),
            )
        except (ValidationError, ValueError) as exc:
            problems.append(f"clients row {row_no}: {_fmt(exc)}")
            continue
        if client_id in clients:
            problems.append(f"clients row {row_no}: duplicate client_id {client_id!r}")
            continue
        clients[client_id] = client
    return clients


def _parse_consultants(
    rows: list[Row],
    consultant_skills: dict[str, list[Row]],
    skills: dict[str, Skill],
    problems: list[str],
) -> dict[str, Consultant]:
    consultants: dict[str, Consultant] = {}
    for row_no, row in rows:
        consultant_id = _text(row["consultant_id"])
        own_skills: list[ConsultantSkill] = []
        seen: set[str] = set()
        for s_no, s_row in consultant_skills.get(consultant_id, []):
            name = _canonical_skill(_text(s_row["skill"]), skills, f"consultant_skills row {s_no}", problems)
            if not name:
                continue
            if name in seen:
                problems.append(f"consultant_skills row {s_no}: duplicate skill {name!r} for {consultant_id}")
                continue
            seen.add(name)
            try:
                own_skills.append(ConsultantSkill(name=name, years=s_row["years"] or 0, is_primary=_bool(s_row["is_primary"])))
            except (ValidationError, ValueError) as exc:
                problems.append(f"consultant_skills row {s_no}: {_fmt(exc)}")
        try:
            consultant = Consultant(
                consultant_id=consultant_id,
                full_name=_text(row["full_name"]),
                title=_text(row["title"]),
                total_years=row["total_years"],
                city=_text(row["city"]),
                state=_text(row["state"]),
                open_to_remote=_bool(row["open_to_remote"]),
                expected_rate=row["expected_rate"],
                available_from=_date(row["available_from"]),
                pool=_text(row["pool"]),
                work_authorization=_text(row["work_authorization"]),
                email=_text(row["email"]) or None,
                phone=_text(row["phone"]) or None,
                data_confidence=row["data_confidence"],
                is_deleted=_bool(row["is_deleted"]),
                updated_at=row["updated_at"],
                skills=tuple(sorted(own_skills, key=lambda s: (not s.is_primary, s.name.lower()))),
            )
        except (ValidationError, ValueError) as exc:
            problems.append(f"consultants row {row_no}: {_fmt(exc)}")
            continue
        if consultant_id in consultants:
            problems.append(f"consultants row {row_no}: duplicate consultant_id {consultant_id!r}")
            continue
        consultants[consultant_id] = consultant
    return consultants


def _content_hash(skills: dict[str, Skill], clients: dict[str, Client], consultants: dict[str, Consultant]) -> str:
    payload = {
        "skills": sorted((s.model_dump(mode="json") for s in skills.values()), key=lambda d: d["skill_id"]),
        "clients": [clients[k].model_dump(mode="json") for k in sorted(clients)],
        "consultants": [consultants[k].model_dump(mode="json") for k in sorted(consultants)],
    }
    raw = json.dumps(payload, sort_keys=True, separators=(",", ":"), default=str)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:12]


__all__ = ["ExcelMasterSource", "REQUIRED_COLUMNS"]
