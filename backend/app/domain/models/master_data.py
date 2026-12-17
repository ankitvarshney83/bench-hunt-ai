"""Master data models: clients and consultant profiles.

These are the app-level models every master data source returns. A source
(Excel today, Snowflake later) maps its own columns into these models, so no
source-specific column name ever leaks into the services.
"""

from __future__ import annotations

from datetime import date, datetime
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, field_validator

Relationship = Literal["Active", "Past", "New"]
Pool = Literal["Bench", "Talent pool"]
WorkAuthorization = Literal["US Citizen", "Green Card", "H-1B", "EAD"]


class _Frozen(BaseModel):
    model_config = ConfigDict(frozen=True, extra="forbid")


class Skill(_Frozen):
    skill_id: int = Field(ge=1)
    name: str = Field(min_length=1)
    category: str = Field(min_length=1)


class PastPlacement(_Frozen):
    role_title: str = Field(min_length=1)
    placed_on: date


class Client(_Frozen):
    client_id: str = Field(pattern=r"^CL-\d{4}$")
    name: str = Field(min_length=1)
    industry: str = Field(min_length=1)
    city: str
    state: str = Field(pattern=r"^[A-Z]{2}$|^$")
    relationship: Relationship
    data_confidence: float = Field(ge=0, le=1)
    is_deleted: bool = False
    updated_at: datetime
    tech_stack: tuple[str, ...] = ()
    past_placements: tuple[PastPlacement, ...] = ()


class ConsultantSkill(_Frozen):
    name: str = Field(min_length=1)
    years: int = Field(ge=0, le=40)
    is_primary: bool = False


class Consultant(_Frozen):
    consultant_id: str = Field(pattern=r"^CN-\d{4}$")
    full_name: str = Field(min_length=1)
    title: str = Field(min_length=1)
    total_years: int = Field(ge=0, le=50)
    city: str
    state: str = Field(pattern=r"^[A-Z]{2}$|^$")
    open_to_remote: bool
    expected_rate: float = Field(gt=0, description="Expected pay rate in USD per hour")
    available_from: date
    pool: Pool
    # Informational only. It is shown to recruiters and is never used in scoring.
    work_authorization: WorkAuthorization
    email: str | None = None
    phone: str | None = None
    data_confidence: float = Field(ge=0, le=1)
    is_deleted: bool = False
    updated_at: datetime
    skills: tuple[ConsultantSkill, ...] = ()

    @field_validator("email")
    @classmethod
    def _demo_safe_email(cls, value: str | None) -> str | None:
        # Demo data must never contain a real-looking mailbox.
        if value is not None and not value.endswith("@example.com"):
            raise ValueError("demo emails must use the example.com domain")
        return value

    @property
    def skill_names(self) -> tuple[str, ...]:
        return tuple(s.name for s in self.skills)
