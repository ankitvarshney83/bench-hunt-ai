# BenchHunt AI

A US staffing showcase: a recruiter creates a job order (manually or with AI), runs a match, and gets ranked consultants and client prospects with an explainable score.

> Personal showcase project. All companies and people in the data are invented.

## Status

| Piece | State |
|---|---|
| Master data (Excel source, factory, validation) | ✅ built |
| App database, jobs, match engine, pipeline | planned |
| React frontend | planned |

## Architecture in one line

React UI → FastAPI → Service Manager → Services → (cache manager · master source factory · repositories) → Excel / Snowflake · Redis · PostgreSQL

Master data (clients, consultant profiles) lives in an **external, read-only source**. The source is picked from configuration through a factory:

| `master_source` | Implementation | Status |
|---|---|---|
| `excel` | `ExcelMasterSource` reads `backend/data/master/master_data.xlsx` | demo |
| `snowflake` | `SnowflakeMasterSource` | planned |

Switching the source is a configuration change, not a code change.

## Backend: get started

```bash
cd backend
python -m venv .venv
.venv\Scripts\activate          # Windows  (macOS/Linux: source .venv/bin/activate)
pip install -r requirements.txt

python -m scripts.generate_master_excel   # (re)generate the invented master data
python -m pytest                          # run the tests
```

## Master data workbook

`backend/data/master/master_data.xlsx` has one sheet per table:

| Sheet | What it holds |
|---|---|
| `skills` | skill list with categories |
| `clients` | invented client companies: industry, location, relationship (Active / Past / New) |
| `client_tech_stack` | technologies each client uses |
| `client_past_placements` | roles placed at each client before |
| `consultants` | consultant profiles: title, years, location, remote, expected rate, availability, pool, work authorization (info only, never scored) |
| `consultant_skills` | each consultant's skills with years and primary flag |

You can edit it in Excel. Keep the sheet names and headers; every row is validated and errors name the sheet and row. The data version is a hash of the content, so editing data changes the version (which retires old cache entries) while re-saving without changes does not.
