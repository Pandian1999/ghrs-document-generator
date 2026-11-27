"""Fill the legacy Zenith offer and contract templates."""
import datetime, zipfile, re
from xml.sax.saxutils import escape
from ..docgen import words, dec

GRADES = {
    "Junior": {"on": 56, "off": 28, "break": 20, "leave": 8},
    "Senior": {"on": 28, "off": 28, "break": 23, "leave": 5},
}
COMPANY = "Zenith Group Company for Drilling & Maintenance of Oil Wells Company"

def annual(basic, allowance, off_day, grade):
    g = GRADES[grade]
    return round(((basic + allowance) * g["on"] + off_day * g["off"]) / (g["on"] + g["off"]) * 12)

def fill(form, data, out_path, template_dir):
    grade = data["grade"]
    basic, allowance, off_day = int(dec(data["basic"])), int(dec(data["ot"])), int(dec(data["off"]))
    g = GRADES[grade]
    d = {"name": data["name"], "name_upper": data["name"].upper(), "cid": data["passport"],
         "position": data["position"], "annual": str(annual(basic, allowance, off_day, grade)),
         "basic": str(basic), "basic_words": words(basic), "allow": str(allowance),
         "allow_words": words(allowance), "off": str(off_day), "off_words": words(off_day),
         "work_days_words": words(g["on"], False), "off_days_words": words(g["off"], True).lower(),
         "break_days": str(g["break"]), "leave_days": str(g["leave"]), "company": COMPANY,
         "nationality": data["nationality"], "project": data.get("project", ""),
         "reference": data.get("ref_offer", data.get("ref_contract", "")),
         "mob": data.get("mob", ""), "dem": data.get("dem", ""), "rr": data.get("rr", "")}
    d["annual_words"] = words(int(d["annual"]))
    if form == "offer":
        raw_date = data.get("offer_date", "")
        d["date"] = datetime.date.fromisoformat(raw_date).strftime("%d-%b-%y")
        filename = "zenith_offer.docx"
    elif form == "contract":
        filename = "zenith_contract.docx"
    else:
        raise ValueError("Zenith templates are available for offer letters and contracts only")
    with zipfile.ZipFile(f"{template_dir}/{filename}") as src, zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            content = src.read(item.filename)
            if item.filename == "word/document.xml":
                xml = content.decode("utf8")
                for key, value in d.items():
                    xml = xml.replace("{{" + key + "}}", escape(str(value)))
                if form == "offer":
                    xml = re.sub(r"<w:p\b[^>]*>(?:(?!</w:p>).)*Project:(?:(?!</w:p>).)*?</w:p>", "", xml, flags=re.S)
                # The legacy Zenith files do not contain a reference placeholder.
                # Add the generated reference directly below the document title.
                title = "EMPLOYMENT OFFER" if form == "offer" else "EMPLOYMENT CONTRACT"
                title_start = xml.find(title)
                if title_start >= 0:
                    paragraph_start = xml.rfind("<w:p", 0, title_start)
                    paragraph_end = xml.find("</w:p>", title_start)
                    if paragraph_start >= 0 and paragraph_end >= 0 and d.get("reference"):
                        ref_label = "GHRS Ref: " + escape(str(d["reference"]))
                        xml = xml[:paragraph_end] + "<w:r><w:br/><w:t>" + ref_label + "</w:t></w:r>" + xml[paragraph_end:]
                if "{{" in xml:
                    raise ValueError("Unfilled Zenith template field")
                content = xml.encode("utf8")
            dst.writestr(item, content)
    return out_path
