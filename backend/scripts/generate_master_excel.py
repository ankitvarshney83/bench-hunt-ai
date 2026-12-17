"""Generate the demo master data workbook: invented clients and consultant profiles.

Usage (from the backend folder):
    python -m scripts.generate_master_excel                 # writes data/master/master_data.xlsx
    python -m scripts.generate_master_excel --out other.xlsx --clients 40 --consultants 400 --seed 42

Every company and person in the output is invented. Company names are built
from made-up words; emails use example.com and phone numbers use the
fictional 555-01xx range. The same seed always produces the same data.
"""

from __future__ import annotations

import argparse
import random
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

DEFAULT_OUT = Path(__file__).resolve().parents[1] / "data" / "master" / "master_data.xlsx"
DATA_AS_OF = date(2026, 12, 15)  # fixed reference date so the output never depends on "today"

SKILLS: dict[str, list[str]] = {
    "Data": ["Python", "SQL", "Snowflake", "dbt", "Airflow", "Spark", "Kafka", "Databricks"],
    "Cloud & DevOps": ["AWS", "Azure", "GCP", "Terraform", "Kubernetes", "Docker"],
    "Frontend": ["React", "TypeScript", "JavaScript", "Next.js", "Angular", "CSS"],
    "Backend": ["Java", "Spring Boot", "Node.js", ".NET", "C#", "Go"],
    "Low-code": ["Power Apps", "Power Automate", "Dataverse", "SharePoint", "OutSystems", "ServiceNow"],
    "CRM & ERP": ["Salesforce", "Apex", "SAP ABAP", "Dynamics 365"],
    "QA": ["Selenium", "Cypress", "Playwright", "Jest", "JMeter"],
    "BI": ["Tableau", "Power BI", "Looker"],
}

# role: (core skills, optional skills, weight, base hourly rate)
ROLES: dict[str, tuple[list[str], list[str], int, int]] = {
    "Data Engineer": (["Python", "SQL"], ["Snowflake", "dbt", "Airflow", "Spark", "Kafka", "Databricks", "AWS", "Azure"], 14, 58),
    "Power Platform Developer": (["Power Apps", "Power Automate"], ["Dataverse", "SharePoint", "Azure", "SQL", "Dynamics 365"], 10, 50),
    "React Developer": (["React", "JavaScript"], ["TypeScript", "Next.js", "CSS", "Jest", "Node.js"], 11, 52),
    "Java Backend Developer": (["Java", "Spring Boot"], ["SQL", "Docker", "Kubernetes", "Kafka", "AWS"], 11, 55),
    ".NET Developer": ([".NET", "C#"], ["Azure", "SQL", "Angular", "Docker"], 8, 52),
    "Salesforce Developer": (["Salesforce", "Apex"], ["JavaScript", "SQL"], 6, 56),
    "QA Automation Engineer": (["Selenium"], ["Java", "Cypress", "Playwright", "JMeter", "Python", "Jest"], 9, 42),
    "DevOps Engineer": (["Docker", "Kubernetes"], ["Terraform", "AWS", "Azure", "GCP", "Python", "Go"], 8, 60),
    "BI Developer": (["SQL"], ["Power BI", "Tableau", "Looker", "Python", "Snowflake"], 7, 46),
    "Full Stack Developer": (["JavaScript", "Node.js", "React"], ["TypeScript", "SQL", "AWS", "Docker"], 8, 54),
    "ServiceNow Developer": (["ServiceNow", "JavaScript"], ["SQL"], 3, 55),
    "SAP ABAP Developer": (["SAP ABAP"], ["SQL"], 3, 60),
    "OutSystems Developer": (["OutSystems"], ["SQL", "JavaScript", "Azure"], 2, 50),
}

INDUSTRY_ROLES: dict[str, list[str]] = {
    "Logistics": ["Data Engineer", "DevOps Engineer", "Java Backend Developer"],
    "Healthcare": ["Power Platform Developer", "BI Developer", ".NET Developer", "ServiceNow Developer"],
    "Banking": ["Java Backend Developer", "Data Engineer", "React Developer", "QA Automation Engineer"],
    "Insurance": ["Salesforce Developer", ".NET Developer", "QA Automation Engineer", "OutSystems Developer"],
    "Retail": ["React Developer", "Full Stack Developer", "Data Engineer"],
    "Energy": ["Data Engineer", "SAP ABAP Developer", "BI Developer"],
    "Telecom": ["QA Automation Engineer", "Java Backend Developer", "DevOps Engineer"],
    "Manufacturing": ["SAP ABAP Developer", "Power Platform Developer", "BI Developer"],
    "Education": ["Power Platform Developer", ".NET Developer", "ServiceNow Developer"],
    "Life Sciences": ["Data Engineer", "BI Developer", "ServiceNow Developer"],
    "Media": ["React Developer", "Full Stack Developer", "DevOps Engineer"],
    "Government": ["ServiceNow Developer", ".NET Developer", "Power Platform Developer"],
}

INDUSTRY_SUFFIX: dict[str, list[str]] = {
    "Logistics": ["Logistics", "Freight"], "Healthcare": ["Health", "Care Network"],
    "Banking": ["Bank", "Financial"], "Insurance": ["Insurance", "Mutual"],
    "Retail": ["Retail Group", "Stores"], "Energy": ["Energy", "Power"],
    "Telecom": ["Telecom", "Networks"], "Manufacturing": ["Manufacturing", "Industries"],
    "Education": ["University", "Learning"], "Life Sciences": ["Pharma", "Biosciences"],
    "Media": ["Media", "Studios"], "Government": ["County Services", "Public Works"],
}

# Made-up words, so generated company names don't match real firms.
COINED = [
    "Velmora", "Tarrowind", "Quillbrook", "Ondrexa", "Brevantis", "Calderine", "Merrivale", "Zentrova",
    "Halvoryn", "Orinthe", "Pelluma", "Saverne", "Trovique", "Lunessa", "Corvanta", "Elmbrae",
    "Fenwyck", "Glenmora", "Ivarra", "Kaldoro", "Lorvane", "Mirabeck", "Norvessa", "Paxtonia",
    "Quenridge", "Rellmont", "Sorivant", "Ulvaro", "Varrick", "Westmora", "Yarrowby", "Zephyrine",
    "Ambrelle", "Bastwick", "Covenly", "Delmora", "Estrevo", "Farrowind", "Hollibrae", "Jorvane",
]

CITIES = [
    ("Dallas", "TX"), ("Austin", "TX"), ("Houston", "TX"), ("Columbus", "OH"), ("Cleveland", "OH"),
    ("Charlotte", "NC"), ("Raleigh", "NC"), ("Phoenix", "AZ"), ("Denver", "CO"), ("Atlanta", "GA"),
    ("Chicago", "IL"), ("Seattle", "WA"), ("Boston", "MA"), ("Hartford", "CT"), ("Jersey City", "NJ"),
    ("New York", "NY"), ("Tampa", "FL"), ("Minneapolis", "MN"), ("Detroit", "MI"), ("Baltimore", "MD"),
]

FIRST = [
    "Aarav", "Abigail", "Aisha", "Alex", "Amelia", "Ana", "Andre", "Ben", "Carlos", "Chen", "Chloe",
    "Daniel", "Deepa", "Diego", "Elena", "Emily", "Ethan", "Fatima", "Grace", "Hannah", "Hiro", "Isaac",
    "Isabel", "James", "Jasmine", "Jordan", "Kavya", "Kevin", "Laila", "Liam", "Lucas", "Maya", "Mei",
    "Mohammed", "Nadia", "Neha", "Noah", "Olivia", "Omar", "Priya", "Rahul", "Ravi", "Rosa", "Sam",
    "Sara", "Sofia", "Tariq", "Tyler", "Vikram", "Wei", "Yusuf", "Zoe",
]
LAST = [
    "Adams", "Ahmed", "Alvarez", "Brooks", "Carter", "Chen", "Clarke", "Das", "Diaz", "Edwards",
    "Fischer", "Garcia", "Gupta", "Hassan", "Hughes", "Iyer", "Jensen", "Kapoor", "Kim", "Kowalski",
    "Lin", "Lopez", "Martins", "Mehta", "Morgan", "Nakamura", "Nguyen", "Novak", "Okafor", "Park",
    "Patel", "Perez", "Quinn", "Rao", "Reyes", "Rivera", "Shah", "Singh", "Sullivan", "Tanaka",
    "Thomas", "Turner", "Varga", "Walsh", "Weber", "Williams", "Wong", "Yadav", "Young", "Zhang",
]

AREA_CODES = ["214", "312", "404", "469", "512", "614", "617", "704", "713", "720", "919", "602"]


def _pick_weighted(rng: random.Random, options: dict[str, int]) -> str:
    return rng.choices(list(options), weights=list(options.values()))[0]


def build_data(clients: int = 40, consultants: int = 400, seed: int = 42) -> dict[str, list[list[object]]]:
    """Return {sheet name: rows (first row = header)} for the whole workbook."""
    if clients > len(COINED):
        raise ValueError(f"at most {len(COINED)} clients are supported")
    rng = random.Random(seed)
    as_of = datetime.combine(DATA_AS_OF, datetime.min.time())

    skill_rows: list[list[object]] = [["skill_id", "name", "category"]]
    for category, names in SKILLS.items():
        for name in names:
            skill_rows.append([len(skill_rows), name, category])

    # ---- clients ----
    client_rows: list[list[object]] = [["client_id", "name", "industry", "city", "state", "relationship",
                                        "data_confidence", "is_deleted", "updated_at"]]
    stack_rows: list[list[object]] = [["client_id", "skill"]]
    placement_rows: list[list[object]] = [["client_id", "role_title", "placed_on"]]
    industries = list(INDUSTRY_ROLES)
    words = rng.sample(COINED, clients)
    for i in range(clients):
        client_id = f"CL-{1001 + i}"
        industry = industries[i % len(industries)]
        city, state = rng.choice(CITIES)
        relationship = _pick_weighted(rng, {"Active": 45, "Past": 30, "New": 25})
        roles = INDUSTRY_ROLES[industry]
        pool = sorted({s for r in roles for s in ROLES[r][0] + ROLES[r][1]})
        stack = rng.sample(pool, k=min(len(pool), rng.randint(5, 7)))
        confidence = round(rng.uniform(0.55, 0.7) if rng.random() < 0.1 else rng.uniform(0.75, 0.99), 2)
        updated = as_of - timedelta(days=rng.randint(1, 200 if confidence < 0.7 else 60), hours=rng.randint(0, 23))
        client_rows.append([client_id, f"{words[i]} {rng.choice(INDUSTRY_SUFFIX[industry])}", industry,
                            city, state, relationship, confidence, rng.random() < 0.03, updated])
        stack_rows += [[client_id, s] for s in sorted(stack)]
        n_placements = 0 if relationship == "New" else rng.randint(1, 6)
        for _ in range(n_placements):
            placed = DATA_AS_OF - timedelta(days=rng.randint(30, 3 * 365))
            placement_rows.append([client_id, rng.choice(roles), placed])

    # ---- consultants ----
    consultant_rows: list[list[object]] = [["consultant_id", "full_name", "title", "total_years", "city", "state",
                                            "open_to_remote", "expected_rate", "available_from", "pool",
                                            "work_authorization", "email", "phone", "data_confidence",
                                            "is_deleted", "updated_at"]]
    cskill_rows: list[list[object]] = [["consultant_id", "skill", "years", "is_primary"]]
    role_weights = {r: v[2] for r, v in ROLES.items()}
    used_names: set[str] = set()
    for i in range(consultants):
        consultant_id = f"CN-{2001 + i}"
        while True:
            full_name = f"{rng.choice(FIRST)} {rng.choice(LAST)}"
            if full_name not in used_names:
                used_names.add(full_name)
                break
        role = _pick_weighted(rng, role_weights)
        core, optional, _, base_rate = ROLES[role]
        years = rng.choice([2, 3, 3, 4, 5, 5, 6, 7, 8, 9, 10, 12, 14, 16])
        title = ("Senior " if years >= 8 else "") + role
        city, state = rng.choice(CITIES)
        rate = round(base_rate + years * 2.4 + rng.uniform(-6, 8))
        available = DATA_AS_OF + timedelta(days=rng.choice([0, 0, 0, 7, 14, 14, 21, 30, 45, 60]))
        confidence = round(rng.uniform(0.5, 0.69) if rng.random() < 0.12 else rng.uniform(0.72, 0.99), 2)
        updated = as_of - timedelta(days=rng.randint(1, 240 if confidence < 0.7 else 45), hours=rng.randint(0, 23))
        slug = full_name.lower().replace(" ", ".")
        consultant_rows.append([
            consultant_id, full_name, title, years, city, state, rng.random() < 0.7, rate, available,
            "Bench" if rng.random() < 0.3 else "Talent pool",
            _pick_weighted(rng, {"US Citizen": 40, "Green Card": 25, "H-1B": 25, "EAD": 10}),
            f"{slug}.{2001 + i}@example.com", f"({rng.choice(AREA_CODES)}) 555-01{rng.randint(0, 99):02d}",
            confidence, rng.random() < 0.02, updated,
        ])
        extra = rng.sample(optional, k=min(len(optional), rng.randint(1, 4)))
        for name in core:
            cskill_rows.append([consultant_id, name, max(1, years - rng.randint(0, 2)), True])
        for name in extra:
            cskill_rows.append([consultant_id, name, max(1, years - rng.randint(1, 5)), False])

    return {
        "skills": skill_rows,
        "clients": client_rows,
        "client_tech_stack": stack_rows,
        "client_past_placements": placement_rows,
        "consultants": consultant_rows,
        "consultant_skills": cskill_rows,
    }


README_LINES = [
    "BenchHunt AI – demo master data",
    "",
    "This workbook plays the role of the external master data system (Snowflake in production).",
    "The app reads it through ExcelMasterSource and never writes to it.",
    "",
    "ALL COMPANIES AND PEOPLE IN THIS FILE ARE INVENTED. Any resemblance to real ones is coincidental.",
    "Emails use example.com and phone numbers use the fictional 555-01xx range.",
    "Work authorization is informational only and is never used in scoring.",
    "",
    "You can edit rows here. Keep the sheet names and column headers; the app validates every row",
    "and reports the sheet and row number of anything invalid.",
    f"Data reference date: {DATA_AS_OF.isoformat()}",
]


def write_workbook(data: dict[str, list[list[object]]], out: Path) -> None:
    wb = Workbook()
    readme = wb.active
    readme.title = "README"
    for line in README_LINES:
        readme.append([line])
    readme["A1"].font = Font(bold=True, size=14)
    readme.column_dimensions["A"].width = 110

    header_fill = PatternFill("solid", fgColor="0F766E")
    for name, rows in data.items():
        ws = wb.create_sheet(name)
        for row in rows:
            ws.append(row)
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(vertical="center")
        ws.freeze_panes = "A2"
        for col_idx, header in enumerate(rows[0], start=1):
            values = [header] + [r[col_idx - 1] for r in rows[1:60]]
            width = max(len(str(v)) for v in values) + 2
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width, 10), 42)
            for cell in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                value = cell[0].value
                if isinstance(value, datetime):
                    cell[0].number_format = "yyyy-mm-dd hh:mm"
                elif isinstance(value, date):
                    cell[0].number_format = "yyyy-mm-dd"

    # Fixed document properties so regenerating doesn't add noise.
    wb.properties.creator = "BenchHunt AI generator"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate invented master data for BenchHunt AI.")
    parser.add_argument("--out", type=Path, default=DEFAULT_OUT)
    parser.add_argument("--clients", type=int, default=40)
    parser.add_argument("--consultants", type=int, default=400)
    parser.add_argument("--seed", type=int, default=42)
    args = parser.parse_args()
    data = build_data(args.clients, args.consultants, args.seed)
    write_workbook(data, args.out)
    counts = ", ".join(f"{k}: {len(v) - 1}" for k, v in data.items())
    print(f"Wrote {args.out} ({counts})")


if __name__ == "__main__":
    main()
