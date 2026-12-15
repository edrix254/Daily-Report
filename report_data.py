"""
report_data.py
==============
Defaults, date / time helpers, the cumulative materials log and the save / reopen logic
for the Daily Site Report app.  No Streamlit code in here, so it can be tested on its own.
"""

import datetime
import io
import json
import re

# ------------------------------------------------------------------ defaults (taken from the sample report)
COVER_DEFAULTS = {
    "title_suffix": "-IES-009-2024-D168 RESIDENTIAL DEVELOPMENT-SITE REPORT.",
    "contractor": "INFREX CONSTRUCTION COMPANY",
    "project": "PROPOSED RESIDENTIAL DEVELOPMENT AT KIJANI RIDGE, TATU CITY ON PLOT L.R. NO. 288671/1 PARCEL D168",
    "location": "TATU CITY, KIAMBU.",
    "client": "MWONDOLO FARM LIMITED",
    "client_address": "P.O. BOX 51660-00200, NAIROBI, KENYA.",
}

DEFAULT_WORKERS = [
    ("Client Representative", 0), ("Foreman", 0), ("EHS Officer", 0), ("Caretaker", 0), ("Masons", 0),
    ("Plant Operator", 0), ("Carpenters", 0), ("Casual Laborers", 0), ("Site Agent", 0), ("Plumbers", 0),
    ("Electricians", 0), ("Steel fixers", 0),
]

DEFAULT_ISSUES = "None"
DEFAULT_SAFETY = "Site safety was OK. Organization of site OK."
DEFAULT_INCIDENTS = "None."
DEFAULT_REMARK = "Accepted"

MAT_FIELDS = ["date", "material", "description", "quantity", "time", "remarks"]
MAT_LABELS = ["DATE", "MATERIAL", "DESCRIPTION", "QUANTITY", "TIME", "REMARKS"]


# ------------------------------------------------------------------ dates
def ordinal_suffix(n):
    return "th" if 10 <= n % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")


def fmt_date(d):
    """date -> '05/11/2026' (the form used in the materials table)."""
    return d.strftime("%d/%m/%Y")


def parse_date(text):
    """'5/11/2026', '05-11-2026' or '2026-11-05' -> date, or None."""
    t = str(text or "").strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return datetime.datetime.strptime(t, fmt).date()
        except ValueError:
            pass
    return None


def norm_date_text(text):
    """Make '9/09/2026' -> '09/09/2026'; anything that is not a date is returned as typed."""
    d = parse_date(text)
    return fmt_date(d) if d else str(text or "").strip()


def cover_date_parts(d):
    """05 / 'th' / 'NOVEMBER 2026' - the cover shows '05th NOVEMBER 2026' with a raised 'th'."""
    return f"{d.day:02d}", ordinal_suffix(d.day), d.strftime("%B %Y").upper()


# ------------------------------------------------------------------ time typed as 1030 / 10:30 / 10.30am ...
_TOKEN = re.compile(r"^\s*(\d{1,2})\s*[:.]?\s*(\d{2})\s*(am|pm)?\s*(?:hrs?|h)?\s*$", re.I)


def norm_time(text):
    """'10:30' -> '1030hrs', '930' -> '0930hrs', '2:15 pm' -> '1415hrs'.  Several times may be separated by '/' or ','.
    Anything that cannot be read is returned as typed."""
    t = str(text or "").strip()
    if not t:
        return ""
    out = []
    for tok in re.split(r"[/,;]+", t):
        tok = tok.strip()
        if not tok:
            continue
        m = _TOKEN.match(tok)
        if not m:
            out.append(tok)
            continue
        h, mi, ap = int(m.group(1)), int(m.group(2)), (m.group(3) or "").lower()
        if ap == "pm" and h < 12:
            h += 12
        if ap == "am" and h == 12:
            h = 0
        out.append(f"{h:02d}{mi:02d}hrs" if h < 24 and mi < 60 else tok)
    return "/".join(out)


# ------------------------------------------------------------------ the form state
def default_state():
    """Everything the form holds, as plain values."""
    return {
        "date": datetime.date.today(),
        "day_no": 1,
        "show_weekday": False,
        "cover": dict(COVER_DEFAULTS),
        "activities": [],           # [{"title": "", "desc": ""}]
        "materials_note": "",
        "materials_today": [],      # [{"date": date, "material": "", ...}]
        "workers": [{"category": c, "number": n} for c, n in DEFAULT_WORKERS],
        "machines_text": "",
        "instructions_text": "",
        "issues": DEFAULT_ISSUES,
        "weather_text": "",
        "safety": DEFAULT_SAFETY,
        "incidents": DEFAULT_INCIDENTS,
    }


def blank_material(day):
    return {"date": day, "material": "", "description": "", "quantity": "", "time": "", "remarks": DEFAULT_REMARK}


def to_json(state):
    d = json.loads(json.dumps(state, default=lambda o: o.isoformat() if isinstance(o, datetime.date) else str(o)))
    d["_app"], d["_v"] = "site-daily-report", 1
    return json.dumps(d, indent=1)


def from_json(text):
    d = json.loads(text)
    if d.get("_app") != "site-daily-report":
        raise ValueError("This is not a saved Daily Site Report file.")
    st = default_state()
    for k, base in st.items():
        if k not in d:
            continue
        if k == "date":
            st[k] = datetime.date.fromisoformat(d[k])
        elif k == "cover":
            st[k] = {**COVER_DEFAULTS, **d[k]}
        elif k == "materials_today":
            rows = []
            for r in d[k]:
                r = dict(r)
                r["date"] = datetime.date.fromisoformat(r["date"]) if r.get("date") else st["date"]
                rows.append({**blank_material(st["date"]), **r})
            st[k] = rows
        else:
            st[k] = d[k]
    return st


def carry_forward(st):
    """Tomorrow's report: same cover details and workers; date and day number + 1;
    activities, today's materials, weather and notes cleared (the materials log already holds yesterday's deliveries)."""
    n = default_state()
    n["cover"] = dict(st["cover"])
    n["workers"] = [dict(w) for w in st["workers"]]
    n["date"] = st["date"] + datetime.timedelta(days=1)
    n["day_no"] = int(st["day_no"]) + 1
    n["show_weekday"] = st["show_weekday"]
    return n


# ------------------------------------------------------------------ materials log
# One entry per material received:  {date: 'dd/mm/yyyy', material, description, quantity, time, remarks, src}
# src = the ISO date of the report that created the entry ('' for entries imported from an older report).
def clean_entry(e):
    out = {k: str(e.get(k) or "").strip() for k in MAT_FIELDS}
    out["date"] = norm_date_text(out["date"])
    out["time"] = norm_time(out["time"])
    out["src"] = str(e.get("src") or "")
    return out


def entry_has_content(e):
    return any(e.get(k, "").strip() for k in ("material", "description", "quantity", "time"))


def load_log(path):
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return [clean_entry(e) for e in data.get("entries", [])]
    except (OSError, ValueError, AttributeError):
        return []


def save_log(path, entries):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump({"_app": "site-materials-log", "entries": entries}, f, indent=1, ensure_ascii=False)
        return True
    except OSError:
        return False


def log_from_json(text):
    d = json.loads(text)
    if d.get("_app") != "site-materials-log":
        raise ValueError("This is not a materials log file.")
    return [clean_entry(e) for e in d.get("entries", [])]


def today_entries(rows, report_date):
    """The materials typed for this report as log entries (empty rows dropped)."""
    out = []
    for r in rows:
        e = clean_entry({**r, "date": fmt_date(r["date"]) if isinstance(r.get("date"), datetime.date) else r.get("date"),
                         "src": report_date.isoformat()})
        if entry_has_content(e):
            out.append(e)
    return out


def merged_materials(log, rows, report_date):
    """The table printed in the report: everything received before (the log, minus anything this same report
    saved earlier) followed by today's entries - so it keeps growing day by day."""
    iso = report_date.isoformat()
    return [e for e in log if e.get("src") != iso] + today_entries(rows, report_date)


def commit_today(log, rows, report_date):
    """The log after adding this report's materials.  Running it again for the same report replaces, not duplicates."""
    return merged_materials(log, rows, report_date)


def group_dates(entries):
    """[(date shown or '', entry)] - the date is shown only on the first row of each run of the same date."""
    out, prev = [], None
    for e in entries:
        out.append(("" if e["date"] == prev else e["date"], e))
        prev = e["date"]
    return out


def parse_materials_docx(data):
    """Read the materials table (header DATE / MATERIAL / DESCRIPTION / QUANTITY / TIME / REMARKS) out of a Word report.
    Rows with an empty date take the date of the row above.  Returns a list of log entries."""
    from docx import Document
    doc = Document(io.BytesIO(data))
    out = []
    for t in doc.tables:
        hdr_i = None
        for i, r in enumerate(t.rows):
            cells = [c.text.strip().upper() for c in r.cells]
            if len(cells) >= 6 and cells[0] == "DATE" and cells[1].startswith("MATERIAL"):
                hdr_i = i
                break
        if hdr_i is None:
            continue
        last_date = ""
        for r in t.rows[hdr_i + 1:]:
            cells = [c.text.strip().replace("\n", " ") for c in r.cells]
            if len(cells) < 6:
                continue
            if cells[0]:
                last_date = norm_date_text(cells[0])
            e = clean_entry({"date": last_date, "material": cells[1], "description": cells[2], "quantity": cells[3],
                             "time": cells[4], "remarks": cells[5], "src": ""})
            e["time"] = cells[4]                         # keep the older wording as written ("1020hrs/1140hrs")
            if entry_has_content(e):
                out.append(e)
    return out
