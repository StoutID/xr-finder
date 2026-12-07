"""
Build the XR Lab Experience Finder (a single self-contained HTML file)
from "UW-Stout VR Program to Degree & Course Map.xlsx".

Usage (from this folder):
    py build_finder.py                       # looks for the .xlsx next to this script
    py build_finder.py "path\\to\\map.xlsx"    # or point at it explicitly

Re-run whenever the spreadsheet changes; it rewrites index.html (upload that to GitHub).
Requires: openpyxl  (py -m pip install openpyxl)
"""
import json
import re
import sys
from datetime import date
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
XLSX_NAME = "UW-Stout VR Program to Degree & Course Map.xlsx"
TEMPLATE = HERE / "finder_template.html"
OUTPUT = HERE / "index.html"

# ---- Settings you may want to change -------------------------------------
LAB_EMAIL = "xrlab@uwstout.edu"          # e.g. "xrlab@uwstout.edu" -- enables the "Email my list" button
LAB_NAME = "UW-Stout XR Lab"
# ---------------------------------------------------------------------------

# Course prefix -> readable subject name (inferred from course titles in the map).
SUBJECTS = {
    "AAE": "Arts Administration & Entrepreneurship", "ABMB": "Biochemistry & Molecular Biology",
    "AEC": "Architecture, Engineering & Construction", "ANTH": "Anthropology",
    "APSS": "Applied Social Science", "ART": "Studio Art", "ARTED": "Art Education",
    "ARTH": "Art History", "BIO": "Biology", "BULGL": "Business Law",
    "BUMGT": "Business Management", "BUMIS": "Management Information Systems",
    "BUMKG": "Marketing", "BUSCM": "Supply Chain Management",
    "CEE": "Computer & Electrical Engineering", "CHEM": "Chemistry",
    "CJR": "Criminal Justice & Rehabilitation", "CNIT": "Computer Networking & IT",
    "COMST": "Communication Studies", "COUN": "Counseling", "CS": "Computer Science",
    "CTE": "Career & Technical Education", "CYBR": "Cybersecurity", "DES": "Design",
    "DMT": "Digital Marketing Technology", "ECE": "Early Childhood Education",
    "EDUC": "Education", "ENGL": "English", "ENGR": "Engineering",
    "ENSC": "Environmental Science", "ESLI": "English as a Second Language",
    "ET": "Engineering Technology", "ETECH": "Engineering Technology (Applied)",
    "FASH": "Fashion Design", "FCSE": "Family & Consumer Sciences Education",
    "FN": "Food & Nutrition", "FREN": "French", "GDD": "Game Design & Development",
    "GEM": "Golf Enterprise / Sports Management", "GEOG": "Geography", "GEOL": "Geology",
    "GER": "German", "HDFS": "Human Development & Family Studies",
    "HIST": "History", "HLTED": "Health Education", "HLTH": "Health",
    "HT": "Hospitality & Tourism", "HWF": "Health, Wellness & Fitness",
    "ICT": "Information & Communication Technologies", "INMGT": "Management & Leadership",
    "JAPN": "Japanese", "LIT": "Literature", "MATH": "Mathematics",
    "MATHED": "Mathematics Education", "MBE": "Marketing & Business Education",
    "ME": "Mechanical Engineering", "MFGE": "Manufacturing Engineering",
    "MSCS": "Math & Computer Science", "MUSIC": "Music", "NANO": "Nanotechnology",
    "PAX": "Peace Studies", "PE": "Physical Education", "PHOTO": "Photography & Video",
    "PHYS": "Physics", "PM": "Property Management", "POLS": "Political Science",
    "PSYC": "Psychology", "RC": "Risk Control & Safety", "REHAB": "Rehabilitation",
    "SMGT": "Sustainability Management", "SOC": "Sociology", "SOCWK": "Social Work",
    "SPAN": "Spanish", "SPED": "Special Education", "STAT": "Statistics",
    "STMED": "Science & Technology Education", "TECED": "Technology Education",
    "TRDIS": "Career Exploration", "TRHRD": "Training & Human Resource Development",
    "VID": "Video Production", "WGS": "Women's, Gender & Sexuality Studies",
}

UNAVAILABLE_RE = re.compile(
    r"discontinued|not available|end of service|reference article|no longer", re.I)


def clean(v):
    if v is None:
        return ""
    return re.sub(r"[ \t]+", " ", str(v)).strip()


def lines(v):
    return [s.strip() for s in clean(v).split("\n") if s.strip()]


def platform_tags(tech, store):
    t = f"{tech} {store}".lower()
    tags = []
    if re.search(r"standalone|quest|managexr|meta(?! rift)", t):
        tags.append("Standalone headset (Quest)")
    if re.search(r"pcvr|\bpc\b|steam|viveport|rift|revit|autodesk", t):
        tags.append("PC VR")
    if re.search(r"web|browser", t):
        tags.append("Web browser")
    if re.search(r"360|youtube|meta quest tv", t):
        tags.append("360° video")
    if re.search(r"mobile|laptop|\bmac\b|linux", t):
        tags.append("Desktop / mobile")
    if not tags:
        tags.append("Platform not verified")
    return tags


def cost_tag(price, notes):
    p = price.lower()
    if "free through managexr" in notes.lower():
        return "Free"
    if "free" in p:
        if re.search(r"trial|tier|plan|paid|subscription|premium|demo|contact|pricing|[$€]", p):
            return "Free tier / trial"
        return "Free"
    if re.search(r"contact|custom|quote|subscription|licens|enterprise|per user|per seat|"
                 r"/\s?(month|year|headset|user|seat)|annual|monthly", p):
        return "Subscription / contact vendor"
    if re.search(r"\$\s?\d", p):
        return "One-time purchase"
    return "Price not listed"


def find_xlsx():
    if len(sys.argv) > 1:
        return Path(sys.argv[1])
    for cand in (HERE / XLSX_NAME, HERE.parent / XLSX_NAME):
        if cand.exists():
            return cand
    sys.exit(f"Could not find '{XLSX_NAME}'. Pass its path as an argument.")


def main():
    src = find_xlsx()
    wb = openpyxl.load_workbook(src, data_only=True, read_only=True)
    ws = wb["VR Program Map"]
    it = ws.iter_rows(values_only=True)
    header = [clean(h) for h in next(it)]
    col = {h: i for i, h in enumerate(header)}

    def g(row, name):
        i = col.get(name)
        return row[i] if i is not None and i < len(row) else None

    programs = {}
    order = []
    for row in it:
        if not any(row):
            continue
        name = clean(g(row, "VR Program"))
        if not name:
            continue
        key = name.lower()
        p = programs.get(key)
        if p is None:
            p = programs[key] = {
                "n": name, "cats": [], "pri": [], "deg": [], "crs": [], "use": [],
                "notes": [], "desc": "", "tech": "", "store": "", "price": "", "url": "",
            }
            order.append(key)

        def add(lst, vals):
            for v in vals:
                if v and v not in lst:
                    lst.append(v)

        add(p["cats"], [clean(g(row, "Field of Study (from research doc)"))])
        prim = clean(g(row, "Primary Degree"))
        add(p["pri"], [prim])
        add(p["deg"], [prim] + lines(g(row, "Other Relevant Degrees")))
        add(p["crs"], lines(g(row, "Applicable Courses (2026-27 Bulletin)")))
        add(p["use"], [clean(g(row, "How It Supports Learning"))])
        add(p["notes"], [clean(g(row, "Notes"))])
        for fld, colname in (("desc", "Description"), ("tech", "Tech Platform"),
                             ("price", "Price"), ("store", "Software Platform")):
            if not p[fld]:
                p[fld] = clean(g(row, colname))
        if not p["url"]:
            u = clean(g(row, "Website"))
            p["url"] = u if u.lower().startswith("http") else ""

    out = []
    for key in order:
        p = programs[key]
        notes = " ".join(p["notes"])
        price = p["price"]
        if price.lower().startswith("http"):
            p["priceUrl"], price = price, "See vendor pricing page"
        p["price"] = price
        p["plat"] = platform_tags(p["tech"], p["store"])
        p["cost"] = cost_tag(price, notes)
        p["off"] = bool(UNAVAILABLE_RE.search(notes))
        p["subj"] = sorted({c.split("-")[0] for c in p["crs"] if "-" in c.split(" ")[0]})
        out.append(p)

    out.sort(key=lambda p: p["n"].lower())
    payload = {
        "programs": out,
        "subjects": SUBJECTS,
        "built": date.today().isoformat(),
        "source": src.name,
        "labEmail": LAB_EMAIL,
        "labName": LAB_NAME,
    }
    data = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    html = TEMPLATE.read_text(encoding="utf-8").replace("/*__DATA__*/null", data)
    OUTPUT.write_text(html, encoding="utf-8")
    print(f"Wrote {OUTPUT.name}: {len(out)} programs from {src.name}")


if __name__ == "__main__":
    main()
