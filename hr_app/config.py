"""Runtime paths and environment settings for Workforce Desk."""
from pathlib import Path
import os, shutil
from dotenv import load_dotenv

PROJECT_ROOT = Path(__file__).resolve().parent.parent
load_dotenv(PROJECT_ROOT / ".env")
PACKAGE_ROOT = Path(__file__).resolve().parent
RESOURCE_DIR = PACKAGE_ROOT / "resources"
STATIC_DIR = RESOURCE_DIR / "static"
TEMPLATE_DIR = RESOURCE_DIR / "templates"
DATA_DIR = Path(os.environ.get("HR_DATA_DIR", PROJECT_ROOT / "instance")).resolve()
DATA_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR = DATA_DIR / "output"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "hr.db"
FORMS_PATH = RESOURCE_DIR / "forms.json"
CALC_PATH = RESOURCE_DIR / "calc.json"
POSITIONS_PATH = DATA_DIR / "positions.json"
if not POSITIONS_PATH.exists():
    shutil.copyfile(RESOURCE_DIR / "positions.default.json", POSITIONS_PATH)
POSITION_SEED_MARKER = DATA_DIR / ".rig_site_material_man_seeded"
if not POSITION_SEED_MARKER.exists():
    import json
    positions = json.loads(POSITIONS_PATH.read_text(encoding="utf8"))
    changed = False
    for grade in ("Junior", "Senior"):
        if not any(x.casefold() == "rig site material man" for x in positions.get(grade, [])):
            positions.setdefault(grade, []).append("Rig Site Material Man")
            changed = True
    if changed:
        POSITIONS_PATH.write_text(json.dumps(positions, ensure_ascii=False, indent=2), encoding="utf8")
    POSITION_SEED_MARKER.write_text("seeded\n", encoding="utf8")
NATIONALITIES_PATH = DATA_DIR / "nationalities.json"
if not NATIONALITIES_PATH.exists():
    shutil.copyfile(RESOURCE_DIR / "nationalities.default.json", NATIONALITIES_PATH)
SALARY_RULES_PATH = DATA_DIR / "salary_rules.json"
SALARY_RULES_DEFAULT_PATH = RESOURCE_DIR / "salary_rules.default.json"
SALARY_RULES_SEEDED_PATH = DATA_DIR / ".salary_rates_seeded"
if not SALARY_RULES_PATH.exists():
    if SALARY_RULES_DEFAULT_PATH.exists():
        shutil.copyfile(SALARY_RULES_DEFAULT_PATH, SALARY_RULES_PATH)
    else:
        SALARY_RULES_PATH.write_text("[]\n", encoding="utf8")
    SALARY_RULES_SEEDED_PATH.write_text("seeded\n", encoding="utf8")
elif not SALARY_RULES_SEEDED_PATH.exists() and SALARY_RULES_PATH.read_text(encoding="utf8").strip() in ("[]", ""):
    # One-time upgrade for users who already have an empty salary_rules.json.
    if SALARY_RULES_DEFAULT_PATH.exists():
        shutil.copyfile(SALARY_RULES_DEFAULT_PATH, SALARY_RULES_PATH)
    SALARY_RULES_SEEDED_PATH.write_text("seeded\n", encoding="utf8")
OPERATIONS_PATH = RESOURCE_DIR / "operations.json"
