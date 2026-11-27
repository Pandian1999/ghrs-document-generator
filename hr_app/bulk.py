"""Field checking (single + bulk), Excel template and Excel reading."""
import datetime, io, json, os, re
from decimal import Decimal
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from .docgen import dec
from . import calc
from .config import POSITIONS_PATH, NATIONALITIES_PATH, OPERATIONS_PATH, SALARY_RULES_PATH

MAX_ROWS = 300
FORMATS = ("Non-SLDC", "SLDC")
POSITIONS = json.load(open(POSITIONS_PATH, encoding="utf8"))
NATIONALITIES = json.load(open(NATIONALITIES_PATH, encoding="utf8"))
OPERATIONS = json.load(open(OPERATIONS_PATH, encoding="utf8"))
SALARY_RULES = json.load(open(SALARY_RULES_PATH, encoding="utf8"))
SAMPLE = {"format": "Non-SLDC", "grade": "Junior", "name": "Bulu Kumar Behera", "passport": "Z6340536",
          "position": "Roustabout", "basic": "350", "ot": "350", "leave": "148.077", "indem": "148.077",
          "art": "148.077", "city": "Bhubaneswar (BBI)", "mob_from": "Bhubaneswar", "dem_to": "Bhubaneswar",
          "orig_date": "2025-06-28"}

def columns(forms, docs, company="Global"):
    cols, seen = [], set()
    for d in docs:
        for f in forms[d]["fields"]:
            if f.get("companies") and company not in f["companies"]:
                continue
            if f["id"] == "company":
                continue
            if f.get("auto") and f.get("type") == "reference":
                continue
            if f["id"] not in seen:
                seen.add(f["id"]); cols.append(f)
    return cols

def make_template(path, forms, docs, company="Global"):
    cols = columns(forms, docs, company)
    wb = Workbook(); ws = wb.active; ws.title = "Employees"
    lists = wb.create_sheet("Lists")
    lists.append(["Senior_positions", "Junior_positions", "Nationalities", "Operations"] + [f"{op}_rigs" for op in OPERATIONS])
    for i in range(max(len(v) for v in POSITIONS.values())):
        lists.append([POSITIONS["Senior"][i] if i < len(POSITIONS["Senior"]) else None,
                      POSITIONS["Junior"][i] if i < len(POSITIONS["Junior"]) else None])
    for i, value in enumerate(NATIONALITIES, 2):
        lists.cell(i, 3, value)
    for i, value in enumerate(OPERATIONS, 2):
        lists.cell(i, 4, value)
    for j, (op, rigs) in enumerate(OPERATIONS.items(), 5):
        for i, rig in enumerate(rigs, 2):
            lists.cell(i, j, rig)
    for col, key in (("A", "Senior"), ("B", "Junior")):
        n = len(POSITIONS[key])
        wb.defined_names[f"{key}_positions"] = DefinedName(f"{key}_positions", attr_text=f"Lists!${col}$2:${col}${n + 1}")
    wb.defined_names["Nationality_list"] = DefinedName("Nationality_list", attr_text=f"Lists!$C$2:$C${len(NATIONALITIES) + 1}")
    wb.defined_names["Operation_list"] = DefinedName("Operation_list", attr_text=f"Lists!$D$2:$D${len(OPERATIONS) + 1}")
    for j, (op, rigs) in enumerate(OPERATIONS.items(), 5):
        col = lists.cell(1, j).column_letter
        wb.defined_names[f"{op}_rigs"] = DefinedName(f"{op}_rigs", attr_text=f"Lists!${col}$2:${col}${len(rigs) + 1}")
    for col in range(1, 5 + len(OPERATIONS)):
        lists.column_dimensions[lists.cell(1, col).column_letter].width = 24
    green = PatternFill("solid", fgColor="2E7D32")
    letter = {}
    for i, f in enumerate(cols, 1):
        c = ws.cell(row=1, column=i, value=f["label"])
        c.font = Font(bold=True, color="FFFFFF"); c.fill = green
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[c.column_letter].width = 24
        letter[f["id"]] = c.column_letter
        # Keep the example row blank; users enter their own employee and salary data.
    last = MAX_ROWS + 1
    for fid, opts in (("format", '"Non-SLDC,SLDC"'), ("grade", '"Junior,Senior"')):
        if fid in letter:
            dv = DataValidation(type="list", formula1=opts, allow_blank=False)
            ws.add_data_validation(dv); dv.add(f"{letter[fid]}2:{letter[fid]}{last}")
    for fid, formula in (("operation", "=Operation_list"), ("nationality", "=Nationality_list")):
        if fid in letter:
            dv = DataValidation(type="list", formula1=formula, allow_blank=False)
            ws.add_data_validation(dv); dv.add(f"{letter[fid]}2:{letter[fid]}{last}")
    if "rig_no" in letter and "operation" in letter:
        dv = DataValidation(type="list", formula1=f'=INDIRECT(SUBSTITUTE(${letter["operation"]}2," ","_")&"_rigs")', allow_blank=False)
        ws.add_data_validation(dv); dv.add(f"{letter['rig_no']}2:{letter['rig_no']}{last}")
    if "position" in letter and "grade" in letter:
        dv = DataValidation(type="list", formula1=f'=INDIRECT(${letter["grade"]}2&"_positions")', allow_blank=False)
        ws.add_data_validation(dv); dv.add(f"{letter['position']}2:{letter['position']}{last}")
    ws.row_dimensions[1].height = 48; ws.freeze_panes = "A2"
    n = wb.create_sheet("Instructions")
    for r in ["One row = one employee. Start entering employees in row 2; unused rows can stay blank.",
              f"Maximum {MAX_ROWS} employees per upload.",
              "Format: Non-SLDC or SLDC. Grade: Junior or Senior. Each row uses its own matching template.",
              "Choose Operation first; Rig No contains only rigs configured for that operation. Reference numbers and serials are generated by the app.",
              "Project salary rates are filled from the saved operation and rig salary rule where available; otherwise enter the salary values manually.",
              "Position: pick from the list for the grade (Senior positions and Junior positions are different).",
              "Indemnity payment is used only for Non-SLDC rows; for SLDC rows it is ignored.",
              "Leave Reference no. blank to use the standard reference for the format.",
              "Leave dates blank to use today (original contract date is required for amendments).",
              "Dates: 2026-03-01 or 01/03/2026. Amounts in KD with up to 3 decimals (148.077).",
              "Field break basic: blank = same as monthly basic salary.",
              "Do not rename the header row."]:
        n.append([r])
    n.column_dimensions["A"].width = 100
    wb.save(path)

def _s(v):
    if v is None: return ""
    if isinstance(v, (datetime.datetime, datetime.date)): return v.strftime("%Y-%m-%d")
    if isinstance(v, float): return format(Decimal(str(v)).normalize(), "f")
    return str(v).strip()

def _norm(s):
    s = _s(s).lower()
    s = re.sub(r"\s*-\s*blank = auto", "", s).replace("(non-sldc only)", "")
    return re.sub(r"\s+", " ", s).strip()

def read_rows(fileobj, forms, docs, company="Global"):
    try:
        wb = load_workbook(io.BytesIO(fileobj.read()), data_only=True)
    except Exception:
        raise ValueError("Could not read this file. Upload the filled Excel template (.xlsx).")
    ws = wb["Employees"] if "Employees" in wb.sheetnames else wb.active
    cols = columns(forms, docs, company)
    heads = {_norm(c.value): i for i, c in enumerate(ws[1])}
    idx = {f["id"]: heads.get(_norm(f["label"])) for f in cols}
    if idx.get("name") is None or sum(v is not None for v in idx.values()) < len(cols) - 2:
        raise ValueError("This file does not match the template for the chosen documents. Download the template again.")
    rows = []
    for rn, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        d = {k: (_s(r[i]) if i is not None and i < len(r) else "") for k, i in idx.items()}
        d["company"] = company
        if any(v for k, v in d.items() if k != "company"):
            d["_row"] = rn; rows.append(d)
    if not rows: raise ValueError("No employee rows found.")
    if len(rows) > MAX_ROWS: raise ValueError(f"Too many rows ({len(rows)}). Maximum is {MAX_ROWS} per upload.")
    return rows

def _date(v):
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d-%b-%Y", "%d-%b-%y"):
        try: return datetime.datetime.strptime(v, f).date().isoformat()
        except ValueError: pass
    raise ValueError("use a date like 2026-03-01 or 01/03/2026")

def _pick(v, options):
    for o in options:
        if v.strip().lower() == o.lower(): return o
    return None

def _position_key(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").casefold())

def salary_rule(operation, rig_no, position=""):
    matching = [r for r in SALARY_RULES
                if str(r.get("operation", "")).casefold() == str(operation).casefold()
                and str(r.get("rig_no", "")).casefold() == str(rig_no).casefold()]
    if position:
        key = _position_key(position)
        exact = next((r for r in matching if _position_key(r.get("position")) == key
                      or key in [_position_key(x) for x in r.get("position_aliases", [])]), None)
        if exact:
            return exact
    return next((r for r in matching if not r.get("position")), None)

def clean(form, raw, forms):
    """Validate one employee row for a selected company and document."""
    errs, d = [], {}
    raw = dict(raw)
    company = str(raw.get("company", "Global")).strip()
    if company not in ("Global", "Zenith"):
        errs.append("Choose Global or Zenith")
    if form == "amendment" and company != "Global":
        errs.append("Contract amendments are currently available for Global only")
    fmt = _pick(str(raw.get("format", "Non-SLDC")), FORMATS)
    if company == "Global" and not fmt:
        errs.append("Format must be Non-SLDC or SLDC")
    if company == "Zenith":
        fmt = "Non-SLDC"
    g = _pick(str(raw.get("grade", "")), ("Junior", "Senior"))
    if not g:
        errs.append("Grade must be Junior or Senior")
    d["company"], d["format"], d["grade"] = company, fmt or "", g or ""
    operation = _pick(str(raw.get("operation", "")), list(OPERATIONS))
    if not operation:
        errs.append("Choose an operation / project")
    rig_no = _pick(str(raw.get("rig_no", "")), OPERATIONS.get(operation, [])) if operation else None
    if operation and not rig_no:
        errs.append(f"Choose a valid Rig No for {operation}")
    d["operation"], d["rig_no"] = operation or "", rig_no or ""
    saved_salary = salary_rule(operation, rig_no, raw.get("position", "")) if operation and rig_no else None
    salary_art_loaded = False
    if saved_salary:
        for key in ("basic", "ot", "off", "fbasic", "leave", "indem", "art"):
            if not str(raw.get(key, "") or "").strip() and saved_salary.get(key) not in (None, ""):
                raw[key] = str(saved_salary[key])
                if key == "art":
                    salary_art_loaded = True
    auto = {}
    if company == "Global" and fmt and g:
        try:
            auto = calc.compute(fmt, g, dec(raw.get("basic", "")), dec(raw.get("ot", "")),
                                str(raw.get("fbasic", "") or "").strip() or None,
                                {k: raw.get(k, "") for k in ("leave", "indem", "art")})
        except Exception:
            auto = {}
    for f in forms[form]["fields"]:
        k = f["id"]
        if k in ("company", "format", "grade"):
            continue
        if f.get("companies") and company not in f["companies"]:
            d[k] = ""; continue
        v = str(raw.get(k, "") or "").strip()
        if f.get("type") == "reference" and f.get("auto"):
            d[k] = ""; continue
        if not v and f.get("auto") and company == "Global":
            v = auto.get(k, "")
        if not v:
            if f.get("default_by_format") and fmt in f["default_by_format"]:
                v = f["default_by_format"][fmt]
            elif f.get("default") == "today":
                v = datetime.date.today().isoformat()
            elif f.get("default"):
                v = f["default"]
        if not v:
            if f.get("optional") or fmt in f.get("optional_for", []):
                d[k] = ""; continue
            errs.append(f["label"] + " is empty"); continue
        try:
            if f.get("type") == "amount":
                dec(v)
            elif f.get("type") == "date":
                v = _date(v)
            elif f.get("type") == "position" and g:
                pos = _pick(v, POSITIONS[g])
                if not pos:
                    raise ValueError(f"'{v}' is not a {g} position")
                v = pos
            elif f.get("type") == "nationality":
                nationality = _pick(v, NATIONALITIES)
                if not nationality:
                    raise ValueError(f"'{v}' is not in the nationality list")
                v = nationality
        except ValueError as e:
            errs.append(f"{f['label']}: {e}"); continue
        d[k] = v
    if company == "Global" and fmt == "SLDC" and not errs and not salary_art_loaded and str(raw.get("art", "") or "").strip() and str(raw.get("indem", "") or "").strip():
        try:
            d["art"] = str(dec(raw["art"]) + dec(raw["indem"]))
        except ValueError:
            pass
    return d, errs
