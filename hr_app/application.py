import json, os, re, shlex, sqlite3, subprocess, uuid, datetime, time, secrets, hmac, threading, zipfile, logging
from functools import wraps
from flask import Flask, jsonify, request, send_from_directory, session
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.middleware.proxy_fix import ProxyFix
from .docgen import fill, dec
from . import bulk, calc
from .services.zenith import fill as fill_zenith
from .config import PROJECT_ROOT, OUTPUT_DIR, FORMS_PATH, STATIC_DIR, TEMPLATE_DIR, DB_PATH, POSITIONS_PATH, DATA_DIR, NATIONALITIES_PATH, SALARY_RULES_PATH

BASE = str(PROJECT_ROOT)
OUT = str(OUTPUT_DIR)
FORMS = json.load(open(FORMS_PATH, encoding="utf8"))
_s = os.environ.get("SOFFICE", "soffice").strip('"')
if not os.path.isfile(_s) and os.name == "nt":
    for _candidate in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.isfile(_candidate):
            _s = _candidate
            break
SOFFICE = [_s] if os.path.isfile(_s) else shlex.split(_s)
ROLES = ("manager", "tl", "employee")
SOFFICE_LOCK = threading.Lock()
JOBS = {}

def to_pdf(docx_paths, chunk=15):
    """Convert Word files to PDF in small batches (keeps the command short and lets us report progress)."""
    for i in range(0, len(docx_paths), chunk):
        part = docx_paths[i:i + chunk]
        with SOFFICE_LOCK:
            subprocess.run(SOFFICE + ["--headless", "--convert-to", "pdf", "--outdir", OUT] + part,
                           check=True, capture_output=True, timeout=600)
        yield i + len(part)

app = Flask(__name__, static_folder=str(STATIC_DIR), static_url_path="/static")
APP_ENV = os.environ.get("APP_ENV", "development").lower()
SECRET_KEY = os.environ.get("SECRET_KEY", "")
if APP_ENV == "production" and len(SECRET_KEY) < 40:
    raise RuntimeError("Set a strong SECRET_KEY (at least 40 characters) in the production environment.")
app.secret_key = SECRET_KEY or secrets.token_urlsafe(48)
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)
app.config.update(
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SECURE=os.environ.get("COOKIE_SECURE", "0").lower() in ("1", "true", "yes"),
    PERMANENT_SESSION_LIFETIME=datetime.timedelta(days=30),
    MAX_CONTENT_LENGTH=10 * 1024 * 1024,
)

@app.before_request
def csrf_protect():
    if request.method in ("GET", "HEAD", "OPTIONS"):
        return None
    expected = session.get("csrf_token", "")
    supplied = request.headers.get("X-CSRF-Token", "")
    if not expected or not supplied or not hmac.compare_digest(expected, supplied):
        return jsonify(error="Request security check failed. Refresh and try again."), 400

@app.get("/api/csrf")
def csrf_token():
    token = session.get("csrf_token")
    if not token:
        token = secrets.token_urlsafe(32)
        session["csrf_token"] = token
    return jsonify(token=token)

@app.get("/api/health")
def health():
    return jsonify(status="ok")

@app.after_request
def security_headers(response):
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "SAMEORIGIN"
    response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    response.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=()"
    response.headers["Content-Security-Policy"] = "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; frame-src 'self'; object-src 'self'; base-uri 'self'; form-action 'self'"
    if request.is_secure:
        response.headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
    return response

def db():
    c = sqlite3.connect(DB_PATH, timeout=30)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA busy_timeout=30000")
    c.execute("PRAGMA journal_mode=WAL")
    c.execute("""CREATE TABLE IF NOT EXISTS users(username TEXT PRIMARY KEY, name TEXT, password_hash TEXT,
                 role TEXT, tl TEXT, active INTEGER DEFAULT 1)""")
    c.execute("""CREATE TABLE IF NOT EXISTS history(id TEXT PRIMARY KEY, created TEXT, user TEXT,
                 form TEXT, employee TEXT, file TEXT, output TEXT DEFAULT 'both')""")
    c.execute("""CREATE TABLE IF NOT EXISTS bulk(id TEXT PRIMARY KEY, created TEXT, user TEXT, count INTEGER)""")
    if "output" not in {r[1] for r in c.execute("PRAGMA table_info(history)").fetchall()}:
        c.execute("ALTER TABLE history ADD COLUMN output TEXT NOT NULL DEFAULT 'both'")
    history_columns = {r[1] for r in c.execute("PRAGMA table_info(history)").fetchall()}
    for name, sql_type, default in (
        ("operation", "TEXT", "''"), ("rig_no", "TEXT", "''"), ("serial", "INTEGER", "NULL"),
        ("reference", "TEXT", "''"), ("passport", "TEXT", "''"), ("data_json", "TEXT", "'{}'"),
    ):
        if name not in history_columns:
            c.execute(f"ALTER TABLE history ADD COLUMN {name} {sql_type} DEFAULT {default}")
    c.execute("""CREATE TABLE IF NOT EXISTS project_serials(
                 operation TEXT NOT NULL, rig_no TEXT NOT NULL, ref_year INTEGER NOT NULL,
                 serial INTEGER NOT NULL, passport TEXT NOT NULL, employee TEXT NOT NULL,
                 created TEXT NOT NULL, user TEXT NOT NULL,
                 UNIQUE(operation, rig_no, ref_year, serial),
                 UNIQUE(operation, rig_no, ref_year, passport))""")
    if c.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
        admin_password = os.environ.get("ADMIN_PASSWORD", "")
        if len(admin_password) < 14:
            raise RuntimeError("Set ADMIN_PASSWORD to at least 14 characters before the first launch.")
        c.execute("INSERT INTO users VALUES (?,?,?,?,?,1)",
                  (os.environ.get("ADMIN_USER", "admin"), "Administrator",
                   generate_password_hash(admin_password), "manager", None))
        c.commit()
    return c

FAILS = {}  # username -> (count, first_time)

def me():
    u = session.get("user")
    if not u:
        return None
    r = db().execute("SELECT * FROM users WHERE username=? AND active=1", (u,)).fetchone()
    return r

def need(*roles):
    def deco(f):
        @wraps(f)
        def w(*a, **k):
            u = me()
            if not u:
                return jsonify(error="login"), 401
            if roles and u["role"] not in roles:
                return jsonify(error="Not allowed"), 403
            return f(u, *a, **k)
        return w
    return deco

def visible_sql(u):
    if u["role"] == "manager":
        return "1=1", ()
    if u["role"] == "tl":
        return "(user=? OR user IN (SELECT username FROM users WHERE tl=?))", (u["username"], u["username"])
    return "user=?", (u["username"],)

def ref_year():
    return datetime.date.today().year

def ref_title(form):
    return {"offer": "Offer", "contract": "Contract", "amendment": "Contract-Amendment"}[form]

def make_reference(form, operation, rig_no, year, serial):
    return f"GHRS/{ref_title(form)}/{operation.upper()}-{rig_no}/{year}/{serial:03d}"

def employee_key(data):
    passport = str(data.get("passport", "")).strip().upper()
    if passport:
        return passport
    return "NAME:" + re.sub(r"\s+", " ", str(data.get("name", "")).strip()).casefold()

def reserve_project_serials(assignments, username, year=None):
    """Reserve a serial once per employee/project/year; offer and contract share it."""
    year = year or ref_year()
    c = db(); reserved = []
    try:
        c.execute("BEGIN IMMEDIATE")
        for item in assignments:
            operation, rig_no = item["operation"], str(item["rig_no"])
            identity = employee_key(item)
            existing = c.execute("SELECT serial FROM project_serials WHERE operation=? AND rig_no=? AND ref_year=? AND passport=?",
                                 (operation, rig_no, year, identity)).fetchone()
            if existing:
                reserved.append(int(existing["serial"])); continue
            serial = item.get("requested_serial")
            if serial is None:
                serial = int(c.execute("SELECT COALESCE(MAX(serial),0)+1 FROM project_serials WHERE operation=? AND rig_no=? AND ref_year=?",
                                       (operation, rig_no, year)).fetchone()[0])
            occupied = c.execute("SELECT employee FROM project_serials WHERE operation=? AND rig_no=? AND ref_year=? AND serial=?",
                                 (operation, rig_no, year, serial)).fetchone()
            if occupied:
                raise ValueError(f"Serial {serial:03d} is already assigned for {operation} rig {rig_no}. Choose another starting serial.")
            c.execute("INSERT INTO project_serials(operation,rig_no,ref_year,serial,passport,employee,created,user) VALUES (?,?,?,?,?,?,?,?)",
                      (operation, rig_no, year, serial, identity, str(item.get("name", "")),
                       datetime.datetime.now().isoformat(timespec="seconds"), username))
            reserved.append(int(serial))
        c.commit()
        return reserved, year
    except Exception:
        c.rollback()
        raise
    finally:
        c.close()

def duplicate_documents(c, form, data):
    identity = str(data.get("passport", "")).strip()
    if identity:
        return c.execute("SELECT created,reference FROM history WHERE form=? AND operation=? AND rig_no=? AND UPPER(passport)=UPPER(?) ORDER BY created DESC LIMIT 1",
                         (form, data.get("operation", ""), str(data.get("rig_no", "")), identity)).fetchone()
    return c.execute("SELECT created,reference FROM history WHERE form=? AND operation=? AND rig_no=? AND lower(employee)=lower(?) AND passport='' ORDER BY created DESC LIMIT 1",
                     (form, data.get("operation", ""), str(data.get("rig_no", "")), data.get("name", ""))).fetchone()

@app.get("/")
def index():
    response = send_from_directory(app.static_folder, "index.html")
    # Avoid keeping an old login page in the browser after an application update.
    response.headers["Cache-Control"] = "no-store"
    return response

@app.post("/api/login")
def login():
    d = request.get_json(force=True)
    name = str(d.get("user", "")).strip()
    cnt, t0 = FAILS.get(name, (0, time.time()))
    if cnt >= 5 and time.time() - t0 < 300:
        return jsonify(error="Too many attempts. Wait 5 minutes."), 429
    r = db().execute("SELECT * FROM users WHERE username=? AND active=1", (name,)).fetchone()
    if r and check_password_hash(r["password_hash"], str(d.get("password", ""))):
        FAILS.pop(name, None)
        session.clear(); session["user"] = r["username"]
        # Keep the signed-in session on this browser for the configured 30 days.
        session.permanent = True
        return jsonify(ok=True)
    FAILS[name] = (cnt + 1 if time.time() - t0 < 300 else 1, t0 if time.time() - t0 < 300 else time.time())
    return jsonify(error="Wrong user or password"), 401

@app.post("/api/logout")
def logout():
    session.clear()
    return jsonify(ok=True)

@app.get("/api/me")
@need()
def whoami(u):
    forms = {k: v for k, v in FORMS.items() if u["role"] in v.get("roles", ROLES)}
    return jsonify(user=u["username"], name=u["name"], role=u["role"], forms=forms,
                   positions=bulk.POSITIONS, operations=bulk.OPERATIONS,
                   nationalities=bulk.NATIONALITIES)

@app.post("/api/nationalities")
@need("manager")
def manage_nationalities(u):
    body = request.get_json(force=True)
    action = str(body.get("action", "add"))
    name = re.sub(r"\s+", " ", str(body.get("name", "")).strip())
    old_name = str(body.get("old_name", "")).strip()
    if action not in ("add", "edit", "delete"):
        return jsonify(error="Choose add, edit, or delete"), 400
    if action in ("add", "edit") and (not name or len(name) > 60):
        return jsonify(error="Enter a nationality name up to 60 characters"), 400
    if action == "add":
        if any(x.casefold() == name.casefold() for x in bulk.NATIONALITIES):
            return jsonify(error="That nationality already exists"), 400
        bulk.NATIONALITIES.append(name)
    elif action == "edit":
        index = next((i for i, x in enumerate(bulk.NATIONALITIES) if x.casefold() == old_name.casefold()), None)
        if index is None:
            return jsonify(error="Nationality not found"), 404
        if any(x.casefold() == name.casefold() and i != index for i, x in enumerate(bulk.NATIONALITIES)):
            return jsonify(error="That nationality already exists"), 400
        bulk.NATIONALITIES[index] = name
    else:
        existing = next((x for x in bulk.NATIONALITIES if x.casefold() == old_name.casefold()), None)
        if existing is None:
            return jsonify(error="Nationality not found"), 404
        if len(bulk.NATIONALITIES) <= 1:
            return jsonify(error="Keep at least one nationality in the list"), 400
        bulk.NATIONALITIES.remove(existing)
    bulk.NATIONALITIES.sort(key=str.casefold)
    NATIONALITIES_PATH.write_text(json.dumps(bulk.NATIONALITIES, ensure_ascii=False, indent=2), encoding="utf8")
    return jsonify(ok=True, nationalities=bulk.NATIONALITIES)

@app.get("/api/salary-rules")
@need("manager")
def get_salary_rules(u):
    return jsonify(rules=bulk.SALARY_RULES, operations=bulk.OPERATIONS)

@app.post("/api/salary-rules")
@need("manager")
def save_salary_rule(u):
    body = request.get_json(force=True)
    operation = str(body.get("operation", "")).strip()
    rig_no = str(body.get("rig_no", "")).strip()
    position = re.sub(r"\s+", " ", str(body.get("position", "")).strip())
    if operation not in bulk.OPERATIONS or rig_no not in bulk.OPERATIONS.get(operation, []):
        return jsonify(error="Choose an operation and one of its configured rigs"), 400
    if position and not any(position.casefold() == p.casefold() for p in sum(bulk.POSITIONS.values(), []) + [r.get("position", "") for r in bulk.SALARY_RULES]):
        return jsonify(error="Choose a position in the position library"), 400
    previous = next((x for x in bulk.SALARY_RULES
                     if x.get("operation") == operation and str(x.get("rig_no")) == rig_no
                     and str(x.get("position", "")).casefold() == position.casefold()), {})
    rule = {**previous, "operation": operation, "rig_no": rig_no, "position": position}
    try:
        for key in ("basic", "ot"):
            rule[key] = str(dec(body.get(key, "")))
        for key in ("off", "fbasic", "leave", "indem", "art"):
            value = str(body.get(key, "") or "").strip()
            rule[key] = str(dec(value)) if value else ""
    except ValueError as e:
        return jsonify(error=str(e)), 400
    bulk.SALARY_RULES = [x for x in bulk.SALARY_RULES
                         if not (x.get("operation") == operation and str(x.get("rig_no")) == rig_no
                                 and str(x.get("position", "")).casefold() == position.casefold())]
    bulk.SALARY_RULES.append(rule)
    bulk.SALARY_RULES.sort(key=lambda x: (x["operation"], x["rig_no"]))
    SALARY_RULES_PATH.write_text(json.dumps(bulk.SALARY_RULES, ensure_ascii=False, indent=2), encoding="utf8")
    return jsonify(ok=True, rules=bulk.SALARY_RULES)

@app.post("/api/salary-rules/delete")
@need("manager")
def delete_salary_rule(u):
    body = request.get_json(force=True)
    operation, rig_no, position = str(body.get("operation", "")), str(body.get("rig_no", "")), str(body.get("position", ""))
    old_count = len(bulk.SALARY_RULES)
    bulk.SALARY_RULES = [x for x in bulk.SALARY_RULES
                         if not (x.get("operation") == operation and str(x.get("rig_no")) == rig_no
                                 and str(x.get("position", "")).casefold() == position.casefold())]
    if len(bulk.SALARY_RULES) == old_count:
        return jsonify(error="Salary rule not found"), 404
    SALARY_RULES_PATH.write_text(json.dumps(bulk.SALARY_RULES, ensure_ascii=False, indent=2), encoding="utf8")
    return jsonify(ok=True, rules=bulk.SALARY_RULES)

@app.get("/api/salary-lookup")
@need()
def salary_lookup(u):
    operation, rig_no = request.args.get("operation", ""), request.args.get("rig_no", "")
    position = request.args.get("position", "")
    rule = bulk.salary_rule(operation, rig_no, position)
    return jsonify(rule=rule or {})

@app.post("/api/positions")
@need("manager")
def add_position(u):
    d = request.get_json(force=True)
    grade = str(d.get("grade", "")).strip()
    name = re.sub(r"\s+", " ", str(d.get("name", "")).strip())
    if grade not in ("Junior", "Senior"):
        return jsonify(error="Choose Junior or Senior"), 400
    if not name or len(name) > 80:
        return jsonify(error="Enter a position title up to 80 characters"), 400
    if any(x.casefold() == name.casefold() for x in bulk.POSITIONS[grade]):
        return jsonify(error="That position already exists for this grade"), 400
    bulk.POSITIONS[grade].append(name)
    with open(POSITIONS_PATH, "w", encoding="utf8") as f:
        json.dump(bulk.POSITIONS, f, ensure_ascii=False, indent=2)
    return jsonify(ok=True, positions=bulk.POSITIONS)

@app.post("/api/positions/remove")
@need("manager")
def remove_position(u):
    d = request.get_json(force=True)
    grade, name = str(d.get("grade", "")).strip(), str(d.get("name", "")).strip()
    if grade not in ("Junior", "Senior") or name not in bulk.POSITIONS[grade]:
        return jsonify(error="Position not found"), 404
    if len(bulk.POSITIONS[grade]) <= 1:
        return jsonify(error="Keep at least one position in each grade"), 400
    bulk.POSITIONS[grade].remove(name)
    with open(POSITIONS_PATH, "w", encoding="utf8") as f:
        json.dump(bulk.POSITIONS, f, ensure_ascii=False, indent=2)
    return jsonify(ok=True, positions=bulk.POSITIONS)

@app.post("/api/password")
@need()
def change_password(u):
    d = request.get_json(force=True)
    if not check_password_hash(u["password_hash"], str(d.get("old", ""))):
        return jsonify(error="Old password is wrong"), 400
    if len(str(d.get("new", ""))) < 7:
        return jsonify(error="New password must be at least 7 characters"), 400
    c = db(); c.execute("UPDATE users SET password_hash=? WHERE username=?",
                        (generate_password_hash(d["new"]), u["username"])); c.commit()
    return jsonify(ok=True)

@app.get("/api/calc")
@need()
def calc_api(u):
    try:
        return jsonify(calc.compute(request.args.get("format", ""), request.args.get("grade", ""),
                                    dec(request.args.get("basic", "")), dec(request.args.get("ot", "")),
                                    request.args.get("fbasic", "").strip() or None))
    except Exception:
        return jsonify({})

@app.get("/api/reference/preview")
@need()
def reference_preview(u):
    form = request.args.get("form", "")
    operation = request.args.get("operation", "")
    rig_no = request.args.get("rig_no", "")
    if form not in FORMS or operation not in bulk.OPERATIONS or rig_no not in bulk.OPERATIONS.get(operation, []):
        return jsonify(reference="")
    year = ref_year()
    identity = employee_key({"passport": request.args.get("passport", ""), "name": request.args.get("name", "")})
    c = db()
    existing = c.execute("SELECT serial FROM project_serials WHERE operation=? AND rig_no=? AND ref_year=? AND passport=?",
                         (operation, rig_no, year, identity)).fetchone()
    serial = int(existing["serial"]) if existing else int(c.execute(
        "SELECT COALESCE(MAX(serial),0)+1 FROM project_serials WHERE operation=? AND rig_no=? AND ref_year=?",
        (operation, rig_no, year)).fetchone()[0])
    c.close()
    return jsonify(reference=make_reference(form, operation, rig_no, year, serial))

@app.post("/api/generate")
@need()
def generate(u):
    body = request.get_json(force=True)
    form, data = body.get("form"), body.get("data", {})
    if form not in FORMS or u["role"] not in FORMS[form].get("roles", ROLES):
        return jsonify(error="Unknown or not allowed form"), 400
    d, errs = bulk.clean(form, data, FORMS)
    if errs:
        return jsonify(error="; ".join(errs)), 400
    if d["company"] == "Zenith" and form == "amendment":
        return jsonify(error="Contract amendments are currently available for Global only"), 400
    ref_key = {"offer": "ref_offer", "contract": "ref_contract", "amendment": "ref_amend"}[form]
    c = db()
    duplicate = duplicate_documents(c, form, d)
    c.close()
    if duplicate and not body.get("confirm_duplicate"):
        return jsonify(duplicate=True, reference=duplicate["reference"], created=duplicate["created"],
                       message=f"This employee already has a {FORMS[form]['title'].lower()} for {d['operation']} rig {d['rig_no']}. Generate another copy?"), 409
    try:
        serials, year = reserve_project_serials([dict(d)], u["username"])
        d["serial"] = serials[0]
        d[ref_key] = make_reference(form, d["operation"], d["rig_no"], year, d["serial"])
    except ValueError as e:
        return jsonify(error=str(e)), 409
    try:
        fid = uuid.uuid4().hex[:10]
        safe = re.sub(r"[^A-Za-z0-9]+", "_", d["name"]).strip("_")
        base = f"{FORMS[form]['title'].replace(' ', '_')}-{d['company']}-{d['format']}-{d['grade']}-{safe}-{fid}"
        docx = os.path.join(OUT, base + ".docx")
        if d["company"] == "Zenith":
            fill_zenith(form, d, docx, str(TEMPLATE_DIR))
        else:
            fill(form, d, docx, str(TEMPLATE_DIR))
        for _ in to_pdf([docx]): pass
    except Exception as e:
        return jsonify(error=f"Could not generate: {e}"), 500
    c = db()
    c.execute("INSERT INTO history(id,created,user,form,employee,file,output,operation,rig_no,serial,reference,passport,data_json) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
              (fid, datetime.datetime.now().isoformat(timespec="seconds"), u["username"], form, d["name"], base, "both",
               d["operation"], d["rig_no"], d["serial"], d[ref_key], d.get("passport", ""), json.dumps(d, ensure_ascii=False)))
    c.commit()
    return jsonify(docx=f"/files/{base}.docx", pdf=f"/files/{base}.pdf")

@app.get("/api/history")
@need()
def history(u):
    where, args = visible_sql(u)
    try:
        page = max(1, int(request.args.get("page", "1")))
        per_page = min(100, max(1, int(request.args.get("per_page", "10"))))
    except ValueError:
        return jsonify(error="Invalid page"), 400
    c = db()
    total = int(c.execute(f"SELECT COUNT(*) FROM history WHERE {where}", args).fetchone()[0])
    rows = c.execute(f"""SELECT h.id,h.created,h.user,COALESCE(x.name,h.user) AS by_name,h.form,h.employee,h.file,h.output,
        h.operation,h.rig_no,h.serial,h.reference,h.passport
        FROM history h LEFT JOIN users x ON x.username=h.user WHERE {where}
        ORDER BY h.created DESC LIMIT ? OFFSET ?""", args + (per_page, (page - 1) * per_page)).fetchall()
    c.close()
    return jsonify(items=[dict(r) for r in rows], total=total, page=page, per_page=per_page,
                   pages=max(1, (total + per_page - 1) // per_page))

@app.get("/api/history/<record_id>")
@need()
def history_detail(u, record_id):
    where, args = visible_sql(u)
    row = db().execute(f"SELECT * FROM history WHERE id=? AND {where}", (record_id,) + args).fetchone()
    if not row:
        return jsonify(error="Document record not found"), 404
    out = dict(row)
    try:
        out["data"] = json.loads(out.get("data_json") or "{}")
    except (TypeError, json.JSONDecodeError):
        out["data"] = {}
    out.pop("data_json", None)
    return jsonify(out)

@app.get("/files/<path:name>")
@need()
def files(u, name):
    base = os.path.splitext(name)[0]
    where, args = visible_sql(u)
    ext = os.path.splitext(name)[1].lower()
    if ext not in (".docx", ".pdf"):
        return jsonify(error="Not allowed"), 403
    required = "word" if ext == ".docx" else "pdf"
    ok = db().execute(f"SELECT 1 FROM history WHERE file=? AND (output=? OR output='both') AND {where}",
                      (base, required) + args).fetchone()
    if not ok:
        return jsonify(error="Not allowed"), 403
    return send_from_directory(OUT, name)

# ---- user management (managers only) ----
@app.get("/api/users")
@need("manager")
def users(u):
    rows = db().execute("SELECT username,name,role,tl,active FROM users ORDER BY role,name").fetchall()
    return jsonify([dict(r) for r in rows])

@app.get("/api/team-structure")
@need("manager")
def team_structure(u):
    """Return active account relationships for the manager's live team view."""
    rows = db().execute(
        "SELECT username,name,role,tl FROM users WHERE active=1 ORDER BY name COLLATE NOCASE"
    ).fetchall()
    return jsonify(users=[dict(r) for r in rows])

def clean_user(d, creating):
    un = str(d.get("username", "")).strip()
    nm = str(d.get("name", "")).strip()
    role = d.get("role", "employee"); tl = (d.get("tl") or None)
    if creating and not re.fullmatch(r"[A-Za-z0-9._-]{3,30}", un):
        return None, "Username: 3 to 30 letters, numbers, . _ -"
    if not nm:
        return None, "Enter the full name"
    if role not in ROLES:
        return None, "Unknown role"
    if tl:
        r = db().execute("SELECT 1 FROM users WHERE username=? AND role='tl' AND active=1", (tl,)).fetchone()
        if not r:
            return None, "Team leader not found"
    if role != "employee":
        tl = None
    return dict(username=un, name=nm, role=role, tl=tl), None

@app.post("/api/users")
@need("manager")
def add_user(u):
    d = request.get_json(force=True)
    v, err = clean_user(d, True)
    if err:
        return jsonify(error=err), 400
    if len(str(d.get("password", ""))) < 7:
        return jsonify(error="Password must be at least 7 characters"), 400
    c = db()
    if c.execute("SELECT 1 FROM users WHERE username=?", (v["username"],)).fetchone():
        return jsonify(error="Username already exists"), 400
    c.execute("INSERT INTO users VALUES (?,?,?,?,?,1)",
              (v["username"], v["name"], generate_password_hash(d["password"]), v["role"], v["tl"]))
    c.commit()
    return jsonify(ok=True)

@app.post("/api/users/<username>")
@need("manager")
def edit_user(u, username):
    d = request.get_json(force=True)
    c = db()
    row = c.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
    if not row:
        return jsonify(error="User not found"), 404
    if "active" in d:
        if username == u["username"] and not d["active"]:
            return jsonify(error="You cannot disable yourself"), 400
        c.execute("UPDATE users SET active=? WHERE username=?", (1 if d["active"] else 0, username))
    if d.get("password"):
        if len(d["password"]) < 7:
            return jsonify(error="Password must be at least 7 characters"), 400
        c.execute("UPDATE users SET password_hash=? WHERE username=?", (generate_password_hash(d["password"]), username))
    if "role" in d or "tl" in d or "name" in d:
        nd = {"name": d.get("name", row["name"]), "role": d.get("role", row["role"]), "tl": d.get("tl", row["tl"])}
        if username == u["username"] and nd["role"] != "manager":
            return jsonify(error="You cannot change your own role"), 400
        v, err = clean_user(nd, False)
        if err:
            return jsonify(error=err), 400
        c.execute("UPDATE users SET name=?, role=?, tl=? WHERE username=?", (v["name"], v["role"], v["tl"], username))
    c.commit()
    return jsonify(ok=True)

# ---- bulk generation ----
def _docs_list(v):
    v = v if isinstance(v, list) else str(v or "").split(",")
    return [x for x in ("offer", "contract", "amendment") if x in v]

@app.get("/api/bulk/template")
@need()
def bulk_template(u):
    docs = _docs_list(request.args.get("docs", "offer,contract")) or ["offer"]
    company = request.args.get("company", "Global")
    if company not in ("Global", "Zenith") or (company == "Zenith" and "amendment" in docs):
        return jsonify(error="Choose a valid company and document combination"), 400
    p = os.path.join(OUT, f"HR_bulk_template_{company}_" + "_".join(docs) + ".xlsx")
    bulk.make_template(p, FORMS, docs, company)
    return send_from_directory(OUT, os.path.basename(p), as_attachment=True)

@app.post("/api/bulk/preview")
@need()
def bulk_preview(u):
    f = request.files.get("file")
    docs = _docs_list(request.form.get("docs"))
    company = request.form.get("company", "Global")
    if not f or not docs or company not in ("Global", "Zenith") or (company == "Zenith" and "amendment" in docs):
        return jsonify(error="Choose a valid company, documents, and Excel file"), 400
    try:
        rows = bulk.read_rows(f, FORMS, docs, company)
    except Exception as e:
        return jsonify(error=str(e)), 400
    out, seen, next_serial = [], {}, {}
    history_db = db()
    for r in rows:
        errs, d0 = [], {}
        for form in docs:
            d, e = bulk.clean(form, r, FORMS)
            errs += [x for x in e if x not in errs]
            d0.update({k: v for k, v in d.items() if k not in d0})
        key = d0.get("passport", "")
        if key:
            if key in seen: errs.append(f"Same passport as row {seen[key]}")
            else: seen[key] = r["_row"]
        tot = None
        prior = []
        if not errs:
            tot = str(dec(d0["basic"]) + dec(d0["ot"]))
            project_key = (d0.get("operation", ""), str(d0.get("rig_no", "")), ref_year())
            identity = employee_key(d0)
            registered = history_db.execute("SELECT serial FROM project_serials WHERE operation=? AND rig_no=? AND ref_year=? AND passport=?",
                                            (project_key[0], project_key[1], project_key[2], identity)).fetchone()
            if registered:
                preview_serial = int(registered["serial"])
            else:
                if project_key not in next_serial:
                    next_serial[project_key] = int(history_db.execute("SELECT COALESCE(MAX(serial),0)+1 FROM project_serials WHERE operation=? AND rig_no=? AND ref_year=?",
                                                                       project_key).fetchone()[0])
                preview_serial = next_serial[project_key]
                next_serial[project_key] += 1
            ref_form = docs[0]
            preview_reference = make_reference(ref_form, d0["operation"], d0["rig_no"], project_key[2], preview_serial)
            for form in docs:
                old = duplicate_documents(history_db, form, d0)
                if old:
                    prior.append(dict(form=form, reference=old["reference"], created=old["created"]))
        out.append(dict(row=r["_row"], raw={k: v for k, v in r.items() if k != "_row"}, name=d0.get("name"),
                        passport=d0.get("passport"), position=d0.get("position"), grade=d0.get("grade"), format=d0.get("format"),
                        operation=d0.get("operation"), rig_no=d0.get("rig_no"), reference=preview_reference if not errs else "", reference_duplicate=prior,
                        leave=d0.get("leave"), indem=d0.get("indem"), art=d0.get("art"),
                        total=tot, errors=errs))
    history_db.close()
    return jsonify(rows=out, docs=docs)

def _run_bulk(bid, user, docs, rows, company, serial_start, output_format):
    J = JOBS[bid]
    now = datetime.datetime.now().isoformat(timespec="seconds")
    made, failed = [], []
    try:
        J["stage"] = "Preparing Word files"
        for offset, r in enumerate(rows):
            raw = dict(r.get("raw", {})); rn = r.get("row", "?")
            serial = int(r.get("_assigned_serial", serial_start + offset))
            year = int(r.get("_assigned_year", ref_year()))
            raw["company"] = company
            raw["serial"] = serial
            try:
                items, errs = [], []
                for form in docs:
                    d, e = bulk.clean(form, raw, FORMS); errs += e; items.append((form, d))
                if errs:
                    failed.append(dict(row=rn, name=raw.get("name", ""), error="; ".join(errs))); J["done"] += 1; continue
                for form, d in items:
                    ref_key = {"offer": "ref_offer", "contract": "ref_contract", "amendment": "ref_amend"}.get(form)
                    d["serial"] = serial
                    d[ref_key] = make_reference(form, d["operation"], d["rig_no"], year, serial)
                    safe = re.sub(r"[^A-Za-z0-9]+", "_", d["name"]).strip("_")
                    fid = uuid.uuid4().hex[:10]
                    base = f"{serial:03d}-{d['company']}-{FORMS[form]['title'].replace(' ', '_')}-{d['format']}-{d['grade']}-{safe}-{fid}"
                    if d["company"] == "Zenith":
                        fill_zenith(form, d, os.path.join(OUT, base + ".docx"), str(TEMPLATE_DIR))
                    else:
                        fill(form, d, os.path.join(OUT, base + ".docx"), str(TEMPLATE_DIR))
                    made.append((form, d["name"], safe, base, fid, rn, d["format"] + "-" + d["grade"], d, ref_key))
            except Exception as e:
                failed.append(dict(row=rn, name=raw.get("name", ""), error=str(e)))
            J["done"] += 1
        if not made:
            J.update(state="error", error="No valid rows to generate", failed=failed); return
        if output_format in ("pdf", "both"):
            J["stage"] = "Making PDF files"
            J["pdf_total"] = len(made)
            for n in to_pdf([os.path.join(OUT, m[3] + ".docx") for m in made]):
                J["pdf_done"] = n
        J["stage"] = "Creating ZIP"
        c = db()
        zp = os.path.join(OUT, f"bulk-{bid}.zip")
        with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
            for form, name, safe, base, fid, rn, grade, data, ref_key in made:
                deliver = [("docx", "Word")] if output_format == "word" else ([("pdf", "PDF")] if output_format == "pdf" else [("docx", "Word"), ("pdf", "PDF")])
                for ext, folder in deliver:
                    p = os.path.join(OUT, f"{base}.{ext}")
                    if os.path.exists(p):
                        z.write(p, f"{folder}/{base}.{ext}")
                c.execute("INSERT INTO history(id,created,user,form,employee,file,output,operation,rig_no,serial,reference,passport,data_json) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                          (fid, now, user, form, name, base, output_format, data["operation"], data["rig_no"],
                           data["serial"], data[ref_key], data.get("passport", ""), json.dumps(data, ensure_ascii=False)))
        c.execute("INSERT INTO bulk VALUES (?,?,?,?)", (bid, now, user, len(made)))
        c.commit()
        J.update(state="done", documents=len(made), employees=len({m[5] for m in made}), failed=failed,
                 zip=f"/api/bulk/zip/{bid}")
    except Exception as e:
        J.update(state="error", error=f"Generation stopped: {e}", failed=failed)

@app.post("/api/bulk/generate")
@need()
def bulk_generate(u):
    body = request.get_json(force=True)
    docs = _docs_list(body.get("docs"))
    if not docs:
        return jsonify(error="Choose at least one document"), 400
    company = body.get("company", "Global")
    output_format = body.get("output", "both")
    try:
        serial_start = int(body.get("serial_start", 1))
    except (TypeError, ValueError):
        return jsonify(error="Starting serial must be a whole number"), 400
    if company not in ("Global", "Zenith") or output_format not in ("word", "pdf", "both"):
        return jsonify(error="Choose a valid company and Word/PDF output"), 400
    if company == "Zenith" and "amendment" in docs:
        return jsonify(error="Zenith amendments are not configured"), 400
    if serial_start < 1 or serial_start > 9999999:
        return jsonify(error="Starting serial must be between 1 and 9,999,999"), 400
    rows = body.get("rows", [])[:bulk.MAX_ROWS]
    if not rows:
        return jsonify(error="Select at least one valid employee row"), 400
    if serial_start + len(rows) - 1 > 9999999:
        return jsonify(error="The selected batch exceeds the maximum serial number"), 400
    validated, duplicates, assignments = [], [], []
    c = db()
    for index, row in enumerate(rows):
        raw = dict(row.get("raw", {})); raw["company"] = company
        doc_values, errors = {}, []
        for form in docs:
            d, errs = bulk.clean(form, raw, FORMS)
            errors.extend(errs)
            doc_values = d
            old = duplicate_documents(c, form, d) if not errs else None
            if old:
                duplicates.append(dict(row=row.get("row"), name=d.get("name", ""), form=form,
                                       reference=old["reference"], created=old["created"]))
        if errors:
            c.close()
            return jsonify(error=f"Row {row.get('row', '?')}: " + "; ".join(dict.fromkeys(errors))), 400
        validated.append(row)
        assignments.append(dict(operation=doc_values["operation"], rig_no=doc_values["rig_no"],
                                passport=doc_values.get("passport", ""), name=doc_values.get("name", ""),
                                requested_serial=serial_start + index))
    c.close()
    if duplicates and not body.get("allow_duplicates"):
        return jsonify(duplicates=duplicates, confirm_duplicate=True,
                       message="Some selected employees already have these documents for this operation and rig. Generate them again?"), 409
    try:
        serials, year = reserve_project_serials(assignments, u["username"])
    except ValueError as e:
        return jsonify(error=str(e)), 409
    for row, serial in zip(validated, serials):
        row["_assigned_serial"] = serial
        row["_assigned_year"] = year
    bid = uuid.uuid4().hex[:10]
    JOBS[bid] = dict(user=u["username"], state="running", stage="Starting", done=0, total=len(rows), pdf_done=0, pdf_total=0)
    threading.Thread(target=_run_bulk, args=(bid, u["username"], docs, rows, company, serial_start, output_format), daemon=True).start()
    return jsonify(job=bid)

@app.get("/api/bulk/status/<bid>")
@need()
def bulk_status(u, bid):
    J = JOBS.get(bid)
    if not J or (J["user"] != u["username"] and u["role"] != "manager"):
        return jsonify(error="Job not found"), 404
    return jsonify({k: v for k, v in J.items() if k != "user"})

@app.get("/api/bulk/zip/<bid>")
@need()
def bulk_zip(u, bid):
    row = db().execute("SELECT user FROM bulk WHERE id=?", (bid,)).fetchone()
    if not re.fullmatch(r"[0-9a-f]{10}", bid) or not row or (row["user"] != u["username"] and u["role"] != "manager"):
        return jsonify(error="Not allowed"), 403
    return send_from_directory(OUT, f"bulk-{bid}.zip", as_attachment=True, download_name="HR_documents.zip")




