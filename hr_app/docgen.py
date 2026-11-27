"""Fills the Global HR Solutions Word templates (yellow fields only). No mail merge."""
import datetime, zipfile, re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from xml.sax.saxutils import escape

ONES = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven",
        "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"]
TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"]

def words(n, use_and=True):
    """1..999999 in English. use_and: 'Three Hundred and Fifty' (True) or 'One Hundred Forty-Eight' (False)."""
    n = int(n)
    if n == 0:
        return "Zero"
    parts = []
    if n >= 1000:
        parts.append(words(n // 1000, use_and) + " Thousand"); n %= 1000
        if n and n < 100 and use_and: parts.append("and")
    if n >= 100:
        parts.append(ONES[n // 100] + " Hundred"); n %= 100
        if n and use_and: parts.append("and")
    if n >= 20:
        parts.append(TENS[n // 10] + ("-" + ONES[n % 10] if n % 10 else ""))
    elif n > 0:
        parts.append(ONES[n])
    return " ".join(parts)

def dec(v):
    """Any positive number: 150, 150.000, 150.92, 150.056 or a long Excel result (rounded to 3 decimals = fils)."""
    try:
        d = Decimal(str(v).replace(",", "").strip())
    except InvalidOperation:
        raise ValueError(f"'{v}' is not a number")
    d = d.quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)
    if d <= 0:
        raise ValueError(f"'{v}' must be more than 0")
    return d

def kd(v):
    """KD 350/- (Kuwaiti Dinars Three Hundred and Fifty Only)  |  KD 148.077/- (... and Seventy-Seven Fils Only)"""
    d = dec(v)
    whole = int(d); fils = int((d - whole) * 1000)
    if fils == 0:
        return f"KD {whole}/- (Kuwaiti Dinars {words(whole)} Only)"
    w = words(whole, False) if whole else ""
    f = words(fils, False)
    txt = (w + " and " if w else "") + f + " Fils"
    return f"KD {d}/- (Kuwaiti Dinars {txt} Only)"

def _d(v):
    return datetime.date.fromisoformat(v)

FORMATS = {"Non-SLDC": "nonsldc", "SLDC": "sldc"}

def _amt(v, key, val):
    t = kd(val)
    v[key + "_kd"] = t
    v[key + "_nokd"] = t[3:]          # used where the template already prints "KD " before the field

def build_values(form, d):
    basic, ot = dec(d["basic"]), dec(d["ot"])
    fb = dec(d["fbasic"]) if str(d.get("fbasic", "")).strip() else basic
    v = {"name": d["name"], "position": d["position"], "city": d["city"]}
    _amt(v, "total", basic + ot); _amt(v, "basic", basic); _amt(v, "ot", ot); _amt(v, "fbasic", fb)
    _amt(v, "leave", dec(d["leave"])); _amt(v, "art", dec(d["art"]))
    if str(d.get("indem", "")).strip():           # indemnity line exists only in the Non-SLDC formats
        _amt(v, "indem", dec(d["indem"]))
    if form == "offer":
        v.update(ref=d["ref_offer"], offer_date=_d(d["offer_date"]).strftime("%d-%b-%y"),
                 passport=d["passport"], nationality=d["nationality"], project=d.get("project", ""))
    elif form == "contract":
        x = _d(d["contract_date"])
        v.update(ref_line="Ref: " + d["ref_contract"], contract_date=f"{x.day}/{x.month}/{x.year}",
                 passport=d["passport"], nationality=d["nationality"], project=d["project"],
                 mob_from=d["mob_from"], dem_to=d["dem_to"])
    elif form == "amendment":
        v.update(ref_line="Ref: " + d["ref_amend"], eff_date=_d(d["eff_date"]).strftime("%d-%b-%Y"),
                 orig_ref_line="Ref: " + d["orig_ref"], orig_date=_d(d["orig_date"]).strftime("%d-%B-%Y"),
                 project=d["project"])
    return v

def fill(form, d, out_path, template_dir="templates"):
    grade = d["grade"].lower()
    v = build_values(form, d)
    src = zipfile.ZipFile(f"{template_dir}/{form}_{grade}_{FORMATS[d['format']]}.docx")
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as out:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "word/document.xml":
                x = data.decode("utf8")
                for k, val in v.items():
                    x = x.replace("{{" + k + "}}", escape(val))
                if form == "offer":
                    x = re.sub(r"<w:p\b[^>]*>(?:(?!</w:p>).)*Project:(?:(?!</w:p>).)*?</w:p>", "", x, flags=re.S)
                if "{{" in x:
                    raise ValueError("Unfilled tag: " + x[x.index("{{"):x.index("{{") + 25])
                data = x.encode("utf8")
            out.writestr(item, data)
    return out_path
