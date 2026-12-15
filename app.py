"""
Daily Site Report
-----------------
Tabs:  Home  |  Daily report  |  Materials log

Run locally:
    pip install -r requirements.txt
    streamlit run app.py

Keep these files in the SAME folder:
    app.py  version.py  report_data.py  report_docx.py  logo.png  data/materials_log.json
"""

import base64
import json
import os

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Daily Site Report", page_icon="🏗️", layout="wide")

import report_data as rd              # noqa: E402
import report_docx as dx              # noqa: E402
from version import VERSION, RELEASE_DATE   # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(HERE, "data")
LOG_FILE = os.path.join(DATA_DIR, "materials_log.json")
LOGO_FILE = os.path.join(HERE, "logo.png")
os.makedirs(DATA_DIR, exist_ok=True)
ss = st.session_state

IMG_TYPES = ["jpg", "jpeg", "png"]
TEXT_KEYS = ["materials_note", "machines_text", "instructions_text", "issues", "weather_text", "safety", "incidents"]
COVER_KEYS = list(rd.COVER_DEFAULTS)

if "log" not in ss:
    ss["log"] = rd.load_log(LOG_FILE)
if "logo_default" not in ss:
    try:
        with open(LOGO_FILE, "rb") as f:
            ss["logo_default"] = f.read()
    except OSError:
        ss["logo_default"] = None


# ============================================================ row handling (activities, materials, workers)
def _new_id():
    ss["nid"] = ss.get("nid", 0) + 1
    return ss["nid"]


def add_activity():
    rid = _new_id()
    ss["rows_act"].append(rid)
    ss[f"act|{rid}|title"], ss[f"act|{rid}|desc"] = "", ""


def del_activity(rid):
    ss["rows_act"].remove(rid)
    for f in ("title", "desc"):
        ss.pop(f"act|{rid}|{f}", None)


def move_activity(rid, step):
    rows = ss["rows_act"]
    i = rows.index(rid)
    j = i + step
    if 0 <= j < len(rows):
        rows[i], rows[j] = rows[j], rows[i]


def add_material():
    """A new material row; date, time and remarks are copied from the row above (deliveries come together)."""
    rid = _new_id()
    prev = ss["rows_mat"][-1] if ss["rows_mat"] else None
    base = rd.blank_material(ss["date"])
    if prev is not None:
        for f in ("date", "time", "remarks"):
            base[f] = ss.get(f"mat|{prev}|{f}", base[f])
    ss["rows_mat"].append(rid)
    for f in rd.MAT_FIELDS:
        ss[f"mat|{rid}|{f}"] = base[f] if f in ("date", "time", "remarks") else ""


def del_material(rid):
    ss["rows_mat"].remove(rid)
    for f in rd.MAT_FIELDS:
        ss.pop(f"mat|{rid}|{f}", None)


def add_worker():
    rid = _new_id()
    ss["rows_wrk"].append(rid)
    ss[f"wrk|{rid}|category"], ss[f"wrk|{rid}|number"] = "", 0


def del_worker(rid):
    ss["rows_wrk"].remove(rid)
    ss.pop(f"wrk|{rid}|category", None)
    ss.pop(f"wrk|{rid}|number", None)


# ============================================================ state <-> form
def apply_state(state):
    """Put a whole report (defaults, a saved file or a carry-forward) into the form."""
    for key in [k for k in ss.keys() if isinstance(k, str) and k.split("|")[0] in ("act", "mat", "wrk", "cap")]:
        del ss[key]
    ss["date"], ss["day_no"], ss["show_weekday"] = state["date"], int(state["day_no"]), bool(state["show_weekday"])
    for k in COVER_KEYS:
        ss[f"cv_{k}"] = state["cover"].get(k, rd.COVER_DEFAULTS[k])
    for k in TEXT_KEYS:
        ss[k] = state[k]
    ss["rows_act"], ss["rows_mat"], ss["rows_wrk"] = [], [], []
    for a in state["activities"]:
        rid = _new_id()
        ss["rows_act"].append(rid)
        ss[f"act|{rid}|title"], ss[f"act|{rid}|desc"] = a.get("title", ""), a.get("desc", "")
    for m in state["materials_today"]:
        rid = _new_id()
        ss["rows_mat"].append(rid)
        for f in rd.MAT_FIELDS:
            ss[f"mat|{rid}|{f}"] = m.get(f, "") if f != "date" else m.get("date", state["date"])
    for w in state["workers"]:
        rid = _new_id()
        ss["rows_wrk"].append(rid)
        ss[f"wrk|{rid}|category"], ss[f"wrk|{rid}|number"] = w.get("category", ""), int(w.get("number") or 0)
    ss["ver"] = ss.get("ver", 0) + 1            # new uploader keys, so every photo box starts empty
    ss.pop("docx_bytes", None)


def current_state():
    return {
        "date": ss["date"], "day_no": int(ss["day_no"] or 0), "show_weekday": ss["show_weekday"],
        "cover": {k: ss[f"cv_{k}"] for k in COVER_KEYS},
        "activities": [{"title": ss.get(f"act|{r}|title", ""), "desc": ss.get(f"act|{r}|desc", "")}
                       for r in ss["rows_act"]],
        "materials_note": ss["materials_note"],
        "materials_today": [{f: ss.get(f"mat|{r}|{f}", "") for f in rd.MAT_FIELDS} for r in ss["rows_mat"]],
        "workers": [{"category": ss.get(f"wrk|{r}|category", ""), "number": ss.get(f"wrk|{r}|number", 0)}
                    for r in ss["rows_wrk"]],
        "machines_text": ss["machines_text"], "instructions_text": ss["instructions_text"],
        "issues": ss["issues"], "weather_text": ss["weather_text"], "safety": ss["safety"],
        "incidents": ss["incidents"],
    }


if "ver" not in ss:
    apply_state(rd.default_state())


def _open_saved():
    f = ss.get("up_json")
    if f is None:
        ss["_msg"] = ("warning", "Choose a saved report file first.")
        return
    try:
        state = rd.from_json(f.getvalue().decode("utf-8"))
    except Exception as e:                                        # noqa: BLE001
        ss["_msg"] = ("error", f"That file could not be opened: {e}")
        return
    if ss.get("open_mode", "").startswith("Start the next"):
        state = rd.carry_forward(state)
        ss["_msg"] = ("success", f"Next day's report started: {state['date'].strftime('%A %d/%m/%Y')}, "
                                 f"day {state['day_no']}. Cover details and workers kept; activities, today's "
                                 "materials, weather and photos cleared.")
    else:
        ss["_msg"] = ("success", f"Report of {state['date'].strftime('%d/%m/%Y')} reopened (photos must be added again).")
    apply_state(state)


def _blank():
    apply_state(rd.default_state())
    ss["_msg"] = ("success", "Blank report started.")


# ============================================================ styling
def _logo_b64():
    return base64.b64encode(ss["logo_default"]).decode("ascii") if ss.get("logo_default") else ""


CSS = """
<style>
.hero{background:linear-gradient(120deg,#12365f 0%,#1d5fa8 60%,#3b86d1 100%);border-radius:18px;padding:30px 32px;
      display:flex;align-items:center;justify-content:space-between;gap:24px;margin:4px 0 22px 0;
      box-shadow:0 8px 24px rgba(18,54,95,.25);}
.hero .eyebrow{letter-spacing:.18em;font-size:.72rem;font-weight:700;color:#bcd8f5;margin-bottom:6px;}
.hero h1{color:#fff;font-size:1.85rem;line-height:1.2;margin:0 0 10px 0;padding:0;font-weight:700;}
.hero p{color:#e0eefc;margin:0;font-size:.98rem;line-height:1.5;}
.hero .logo{background:#fff;border-radius:14px;padding:12px 14px;flex:0 0 auto;box-shadow:0 4px 14px rgba(0,0,0,.18);}
.hero .logo img{height:70px;display:block;}
.card{background:#fff;border:1px solid #d3e0ee;border-radius:16px;padding:20px 22px 14px 22px;height:100%;
      box-shadow:0 2px 10px rgba(29,95,168,.08);}
.card .ico{width:44px;height:44px;border-radius:12px;background:#e6eff9;display:flex;align-items:center;
           justify-content:center;font-size:1.4rem;margin-bottom:10px;}
.card h3{color:#12365f;margin:0 0 6px 0;padding:0;font-size:1.15rem;}
.card p{color:#4a5b6d;font-size:.9rem;margin:0 0 8px 0;}
.card ul{color:#33465a;font-size:.86rem;margin:0 0 6px 18px;padding:0;line-height:1.55;}
.steps{display:flex;gap:12px;margin:22px 0 8px 0;flex-wrap:wrap;}
.step{flex:1 1 150px;background:#f1f6fb;border:1px solid #d3e0ee;border-radius:12px;padding:12px 14px;}
.step b{color:#1d5fa8;display:block;font-size:.78rem;letter-spacing:.08em;margin-bottom:3px;}
.step span{color:#33465a;font-size:.86rem;}
.foot{margin-top:26px;padding-top:14px;border-top:1px solid #d3e0ee;color:#6b7c8e;font-size:.8rem;text-align:center;}
@media (max-width:640px){.hero{flex-direction:column;align-items:flex-start}}
</style>
"""


def html(block):
    """Render an HTML block with the indentation flattened (so Markdown never treats it as code)."""
    st.markdown("".join(line.strip() for line in block.splitlines()), unsafe_allow_html=True)


st.markdown(CSS, unsafe_allow_html=True)

LABELS = ["Home", "Daily report", "Materials log"]
CAN_SWITCH = True
try:
    tabs = st.tabs(LABELS, default="Home", key="main_tabs", on_change="rerun")
except TypeError:
    tabs = st.tabs(LABELS)
    CAN_SWITCH = False


def _goto(label):
    ss["main_tabs"] = label


def _open_button(col, label, tab_label, key):
    if CAN_SWITCH:
        col.button(label, key=key, on_click=_goto, args=(tab_label,), type="primary", width="stretch")
    else:
        col.caption(f"Open the “{tab_label}” tab above.")


# ============================================================ HOME
with tabs[0]:
    logo = _logo_b64()
    logo_html = f'<div class="logo"><img src="data:image/png;base64,{logo}" alt="logo"/></div>' if logo else ""
    html(f"""
    <div class="hero">
      <div>
        <div class="eyebrow">CONSTRUCTION SITE · DAILY REPORT</div>
        <h1>From site notes and photos to a finished daily report.</h1>
        <p>Enter the day's activities, materials, workers and photos — get the Word site report in your usual layout.</p>
      </div>
      {logo_html}
    </div>
    """)
    c1, c2 = st.columns(2, gap="medium")
    with c1:
        html("""
        <div class="card"><div class="ico">📝</div>
        <h3>Daily report</h3>
        <p>Everything in the site report, in the same order as the Word file.</p>
        <ul><li>Date and day number</li>
            <li>Activities: title, description, photos with captions</li>
            <li>Materials received, workers, machines, site instructions</li>
            <li>Site issues, weather, safety, accidents and incidents</li></ul></div>
        """)
        _open_button(c1, "Open Daily report  →", "Daily report", "go_report")
    with c2:
        html("""
        <div class="card"><div class="ico">📦</div>
        <h3>Materials log</h3>
        <p>The materials table grows every day — nothing is retyped.</p>
        <ul><li>Today's deliveries are added to the log when you generate the report</li>
            <li>Every report prints all earlier deliveries plus today's</li>
            <li>Correct, delete or import rows (even from an older Word report)</li>
            <li>Download the log as a backup</li></ul></div>
        """)
        _open_button(c2, "Open Materials log  →", "Materials log", "go_log")
    html("""
    <div class="steps">
      <div class="step"><b>1 · ENTER</b><span>Date, day, activities, materials, workers and photos.</span></div>
      <div class="step"><b>2 · CHECK</b><span>Totals and warnings update as you type.</span></div>
      <div class="step"><b>3 · DOWNLOAD</b><span>Get the report as a Word (.docx) file.</span></div>
      <div class="step"><b>4 · SAVE</b><span>Keep the saved file to start tomorrow's report in one step.</span></div>
    </div>
    """)
    html(f'<div class="foot">Daily Site Report &nbsp;·&nbsp; Version {VERSION} &nbsp;·&nbsp; {RELEASE_DATE}</div>')


# ============================================================ widgets for the report tab
def photo_group(key, label, default_caption="", thumbs=True):
    """A multi-photo upload with one caption box per photo.  Returns [(bytes, caption)]."""
    files = st.file_uploader(label, type=IMG_TYPES, accept_multiple_files=True, key=f"up|{ss['ver']}|{key}")
    out = []
    for f in files or []:
        fid = getattr(f, "file_id", None) or f"{f.name}-{f.size}"
        ck = f"cap|{fid}"
        if ck not in ss:
            ss[ck] = default_caption
        c1, c2 = st.columns([1, 5], vertical_alignment="center")
        if thumbs:
            c1.image(f, width=90)
        c2.text_input(f"Caption for {f.name}", key=ck, placeholder=default_caption or "Caption for this photo",
                      label_visibility="collapsed")
        out.append((f.getvalue(), (ss[ck] or "").strip() or default_caption))
    return out


def section_text(label, key, height=90, help_=None, placeholder=None):
    return st.text_area(label, key=key, height=height, help=help_, placeholder=placeholder)


# ============================================================ DAILY REPORT
with tabs[1]:
    st.header("Daily site report")
    st.caption("Fill in the sections below, check the totals, then download the Word report.")

    with st.expander("Start from a saved report (reopen it, or start the next day)"):
        st.file_uploader("Saved report file (.json)", type=["json"], key="up_json")
        st.radio("What do you want to do with it?",
                 ["Reopen it to edit", "Start the next day's report (carry forward)"], key="open_mode")
        b1, b2 = st.columns(2)
        b1.button("Open", on_click=_open_saved, type="primary", width="stretch")
        b2.button("Start a blank report", on_click=_blank, width="stretch")
    if ss.get("_msg"):
        kind, text = ss.pop("_msg")
        getattr(st, kind)(text)

    # ---------------- 1. date and day
    st.subheader("1. Date and day")
    c1, c2, c3, c4 = st.columns([1.2, 1, 1, 1.3], vertical_alignment="bottom")
    c1.date_input("Date", key="date", format="DD/MM/YYYY")
    c2.text_input("Weekday", value=ss["date"].strftime("%A"), disabled=True, help="Worked out from the date.")
    c3.number_input("Day number", key="day_no", min_value=0, step=1,
                    help="The project day shown on the cover, e.g. DAY 166.")
    c4.checkbox("Also print the weekday on the cover", key="show_weekday")
    dd, suf, my = rd.cover_date_parts(ss["date"])
    st.caption(f"The cover will read:  DAY {ss['day_no']}{ss['cv_title_suffix']}   ·   "
               f"{(ss['date'].strftime('%A').upper() + ', ') if ss['show_weekday'] else ''}{dd}{suf} {my}")

    with st.expander("Cover page and project details (kept from your sample report — change only when needed)"):
        st.text_input("Text after the day number", key="cv_title_suffix")
        c1, c2 = st.columns(2)
        c1.text_input("Contractor", key="cv_contractor")
        c2.text_input("Location line", key="cv_location")
        st.text_input("Project", key="cv_project")
        c1, c2 = st.columns(2)
        c1.text_input("Client", key="cv_client")
        c2.text_input("Client address", key="cv_client_address")
        c1, c2 = st.columns([2, 1], vertical_alignment="center")
        up_logo = c1.file_uploader("Company logo for the cover (leave empty to use the saved logo)", type=["png", "jpg", "jpeg"],
                                   key="up_logo")
        use_logo = c2.checkbox("Show a logo on the cover", value=True, key="use_logo")
    with st.expander("Photo size in the report"):
        pc1, pc2 = st.columns(2)
        frame = pc1.radio("Photo shape", list(dx.FRAMES), key="photo_frame", horizontal=True,
                          help="Every photo in the report is cut to this same shape and size.")
        fit_label = pc2.radio("When a photo is a different shape", ["Crop to fill", "Fit whole photo (white edges)"],
                              key="photo_fit", horizontal=True)
        fit = "crop" if fit_label.startswith("Crop") else "fit"

    # ---------------- 2. activities
    st.subheader("2. Activities")
    st.caption("One block per activity: a title, a short description and the photos with their captions. The "
               "Introduction and the Summary of today's activities are made from the titles. In a description, start a "
               "line with “- ” to make it a bullet.")
    act_photos = []
    for n, rid in enumerate(list(ss["rows_act"]), start=1):
        with st.container(border=True):
            h1, h2, h3, h4 = st.columns([6, 0.5, 0.5, 0.5], vertical_alignment="center")
            h1.markdown(f"**Activity {n}**")
            h2.button("↑", key=f"up_act|{rid}", on_click=move_activity, args=(rid, -1), help="Move up")
            h3.button("↓", key=f"dn_act|{rid}", on_click=move_activity, args=(rid, 1), help="Move down")
            h4.button("✕", key=f"del_act|{rid}", on_click=del_activity, args=(rid,), help="Delete this activity")
            st.text_input("Activity title", key=f"act|{rid}|title", placeholder="e.g. Fixing BRC mesh for the first-floor slab")
            st.text_area("Short description", key=f"act|{rid}|desc", height=110,
                         placeholder="What was done today, and what happens next.")
            title = (ss.get(f"act|{rid}|title") or "").strip()
            act_photos.append(photo_group(f"act|{rid}", "Photos for this activity (with captions)", title))
    st.button("＋ Add activity", on_click=add_activity)

    # ---------------- 3. materials
    st.subheader("3. Materials received")
    section_text("Materials received today (a short note)", "materials_note", 70,
                 placeholder="e.g. 1 2” PVC pipe was received on site today.")
    mat_photos = photo_group("materials", "Photos of the materials received (with captions)", "Materials received on site")
    st.markdown("**Materials table — today’s deliveries**")
    st.caption("Add one row per material. The report prints the whole materials log (every earlier delivery) with "
               "today’s rows added at the end. Time can be typed as 1030, 10:30 or 1030hrs.")
    widths = [1.15, 1.6, 1.7, 1.2, 1.1, 1.2, 0.45]
    hc = st.columns(widths)
    for c, h in zip(hc, rd.MAT_LABELS + [""]):
        c.markdown(f"<small><b>{h}</b></small>", unsafe_allow_html=True)
    for rid in list(ss["rows_mat"]):
        cols = st.columns(widths)
        cols[0].date_input("Date", key=f"mat|{rid}|date", format="DD/MM/YYYY", label_visibility="collapsed")
        for ci, f in enumerate(rd.MAT_FIELDS[1:], start=1):
            cols[ci].text_input(f, key=f"mat|{rid}|{f}", label_visibility="collapsed",
                                placeholder={"time": "1030hrs", "quantity": "e.g. 50 bags"}.get(f, ""))
        cols[6].button("✕", key=f"del_mat|{rid}", on_click=del_material, args=(rid,), help="Delete this row")
    st.button("＋ Add material", on_click=add_material)
    today_rows = [{f: ss.get(f"mat|{r}|{f}", "") for f in rd.MAT_FIELDS} for r in ss["rows_mat"]]
    log_rows = rd.merged_materials(ss["log"], today_rows, ss["date"])
    n_today = len(rd.today_entries(today_rows, ss["date"]))
    st.caption(f"The table in the report will have {len(log_rows)} rows: {len(log_rows) - n_today} from the materials log "
               f"and {n_today} added today.")

    # ---------------- 4. workers
    st.subheader("4. Workers on site")
    wc = [3, 1.3, 0.45]
    hc = st.columns(wc)
    hc[0].markdown("<small><b>WORKERS</b></small>", unsafe_allow_html=True)
    hc[1].markdown("<small><b>NUMBER</b></small>", unsafe_allow_html=True)
    for rid in list(ss["rows_wrk"]):
        cols = st.columns(wc)
        cols[0].text_input("Category", key=f"wrk|{rid}|category", label_visibility="collapsed")
        cols[1].number_input("Number", key=f"wrk|{rid}|number", min_value=0, step=1, label_visibility="collapsed")
        cols[2].button("✕", key=f"del_wrk|{rid}", on_click=del_worker, args=(rid,), help="Delete this row")
    st.button("＋ Add worker category", on_click=add_worker)
    workers_total = sum(int(ss.get(f"wrk|{r}|number") or 0) for r in ss["rows_wrk"]
                        if (ss.get(f"wrk|{r}|category") or "").strip())
    st.markdown(f"**Total workers on site: {workers_total}**")

    # ---------------- 5. machines
    st.subheader("5. Machines on site")
    section_text("Machines on site (optional note; leave empty for “None” when there are no photos)", "machines_text", 70)
    machine_photos = photo_group("machines", "Photos of machines on site (with captions)", "Machine on site")

    # ---------------- 6. site instructions
    st.subheader("6. Site instructions")
    section_text("Site instructions (optional note)", "instructions_text", 70)
    instr_photos = photo_group("instructions", "Photo of the site instruction (with caption)", "Site instruction")

    # ---------------- 7. general site issues
    st.subheader("7. General site issues")
    section_text("General site issues", "issues", 90)

    # ---------------- 8. weather
    st.subheader("8. Weather")
    weather_photos = photo_group("weather", "Weather photo (with caption)", "")
    section_text("How was the weather during the day?", "weather_text", 80,
                 placeholder="e.g. The day was cloudy in the morning and mostly sunny in the afternoon.")

    # ---------------- 9. site safety
    st.subheader("9. Site safety")
    section_text("Site safety", "safety", 80)

    # ---------------- 10. accidents and incidents
    st.subheader("10. Accidents and incidents")
    section_text("Accidents and incidents", "incidents", 80)

    # ---------------- check
    st.header("Check")
    state = current_state()
    acts = [a for a in state["activities"] if a["title"].strip()]
    n_photos = (sum(len(g) for g in act_photos) + len(mat_photos) + len(machine_photos) + len(instr_photos)
                + len(weather_photos))
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Activities", len(acts))
    m2.metric("Photos", n_photos)
    m3.metric("Workers on site", workers_total)
    m4.metric("Materials added today", n_today)
    m5.metric("Rows in materials log", len(ss["log"]))

    warnings = []
    if not acts:
        warnings.append("No activities entered for the day.")
    for i, (a, g) in enumerate(zip(state["activities"], act_photos), start=1):
        name = a["title"].strip() or f"Activity {i}"
        if not a["title"].strip() and (a["desc"].strip() or g):
            warnings.append(f"Activity {i} has no title, so it will be left out of the report.")
        elif a["title"].strip() and not a["desc"].strip():
            warnings.append(f"“{name}” has no description.")
        if a["title"].strip() and not g:
            warnings.append(f"“{name}” has no photos.")
    if workers_total == 0:
        warnings.append("The number of workers is 0 — fill in the workers section.")
    for r in rd.today_entries(today_rows, ss["date"]):
        if not r["material"]:
            warnings.append("A materials row has no material name.")
        if r["time"] and not all(t.endswith("hrs") and t[:-3].isdigit() for t in r["time"].split("/")):
            warnings.append(f"Time “{r['time']}” for {r['material'] or 'a material'} is not in the form 1030hrs.")
    if any(f"{ss['date']:%d/%m/%Y}" != e["date"] for e in rd.today_entries(today_rows, ss["date"])):
        warnings.append("Some materials rows have a date different from the report date — check they are correct.")
    if not (ss["weather_text"] or "").strip():
        warnings.append("Weather description is empty.")
    if warnings:
        for w in dict.fromkeys(warnings):
            st.warning(w, icon="⚠️")
    else:
        st.success("Everything needed is filled in.")

    # ---------------- output
    st.header("Download")
    st.checkbox("Add today’s materials to the materials log when I generate the report", value=True, key="commit_log")
    fname = dx.report_filename(state)
    if st.button("Generate Word report", type="primary"):
        try:
            doc_state = dict(state)
            doc_state["activities"] = [{**a, "_index": i} for i, a in enumerate(state["activities"])]
            photos = {"activities": act_photos, "materials": mat_photos, "machines": machine_photos,
                      "instructions": instr_photos, "weather": weather_photos}
            logo_bytes = None
            if use_logo:
                logo_bytes = up_logo.getvalue() if up_logo is not None else ss.get("logo_default")
            ss["docx_bytes"] = dx.build_report(doc_state, photos, log_rows, logo_bytes, frame, fit)
            ss["docx_name"] = fname
            if ss.get("commit_log"):
                ss["log"] = rd.commit_today(ss["log"], today_rows, ss["date"])
                saved = rd.save_log(LOG_FILE, ss["log"])
                ss["_log_msg"] = (f"Materials log updated: {n_today} row(s) for {ss['date']:%d/%m/%Y}; "
                                  f"{len(ss['log'])} rows in total." + ("" if saved else
                                  " (The log could not be written to disk here — download it from the Materials log tab.)"))
        except Exception as e:                                    # noqa: BLE001
            st.error(f"The report could not be created: {e}")
    if ss.get("_log_msg"):
        st.info(ss["_log_msg"])
    if ss.get("docx_bytes"):
        st.download_button("Download Word report", ss["docx_bytes"], file_name=ss.get("docx_name", fname),
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        st.caption("Regenerate after any change — the file above is the version made when you last pressed the button.")

    st.subheader("Save this report")
    st.caption("Download a small file with everything except the photos. Tomorrow, open it under “Start from a saved "
               "report” at the top of this tab and choose “Start the next day's report”.")
    st.download_button("Download saved report (.json)", rd.to_json(state),
                       file_name=f"Day {state['day_no']} - {state['date'].strftime('%d-%m-%Y')} (saved).json",
                       mime="application/json")


# ============================================================ MATERIALS LOG
def _save_log_edits():
    df = ss["log_editor_out"]
    entries = []
    for _, r in df.iterrows():
        e = rd.clean_entry({"date": r["DATE"], "material": r["MATERIAL"], "description": r["DESCRIPTION"],
                            "quantity": r["QUANTITY"], "time": r["TIME"], "remarks": r["REMARKS"],
                            "src": r["Report"] if isinstance(r["Report"], str) else ""})
        if rd.entry_has_content(e):
            entries.append(e)
    ss["log"] = entries
    ok = rd.save_log(LOG_FILE, entries)
    ss["log_ver"] = ss.get("log_ver", 0) + 1
    ss["_log_tab_msg"] = ("success" if ok else "warning",
                          f"Materials log saved ({len(entries)} rows)." if ok else
                          "Saved for this session only — the file could not be written here. Download the log as a backup.")


def _import_docx():
    f = ss.get("up_log_docx")
    if f is None:
        ss["_log_tab_msg"] = ("warning", "Choose a Word report first.")
        return
    try:
        new = rd.parse_materials_docx(f.getvalue())
    except Exception as e:                                        # noqa: BLE001
        ss["_log_tab_msg"] = ("error", f"That file could not be read: {e}")
        return
    if not new:
        ss["_log_tab_msg"] = ("warning", "No materials table (DATE / MATERIAL / DESCRIPTION …) was found in that file.")
        return
    replace = ss.get("log_import_mode", "").startswith("Replace")
    ss["log"] = new if replace else ss["log"] + new
    rd.save_log(LOG_FILE, ss["log"])
    ss["log_ver"] = ss.get("log_ver", 0) + 1
    ss["_log_tab_msg"] = ("success", f"{len(new)} rows read from the Word report; the log now has {len(ss['log'])} rows.")


def _import_json():
    f = ss.get("up_log_json")
    if f is None:
        ss["_log_tab_msg"] = ("warning", "Choose a materials log file first.")
        return
    try:
        ss["log"] = rd.log_from_json(f.getvalue().decode("utf-8"))
    except Exception as e:                                        # noqa: BLE001
        ss["_log_tab_msg"] = ("error", f"That file could not be opened: {e}")
        return
    rd.save_log(LOG_FILE, ss["log"])
    ss["log_ver"] = ss.get("log_ver", 0) + 1
    ss["_log_tab_msg"] = ("success", f"Materials log loaded: {len(ss['log'])} rows.")


with tabs[2]:
    st.header("Materials log")
    st.caption("Every material ever received on site. Each report prints this whole log, so the table grows by "
               "today's rows every day. Edit a cell, add a row at the bottom or delete a row, then press “Save changes”.")
    if ss.get("_log_tab_msg"):
        kind, text = ss.pop("_log_tab_msg")
        getattr(st, kind)(text)

    df = pd.DataFrame([[e["date"], e["material"], e["description"], e["quantity"], e["time"], e["remarks"], e["src"]]
                       for e in ss["log"]], columns=rd.MAT_LABELS + ["Report"])
    c1, c2, c3 = st.columns(3)
    c1.metric("Rows in the log", len(df))
    c2.metric("Delivery days", df["DATE"].nunique() if len(df) else 0)
    c3.metric("Latest date in the log", df["DATE"].map(rd.parse_date).dropna().max().strftime("%d/%m/%Y")
              if len(df) and df["DATE"].map(rd.parse_date).notna().any() else "—")
    out = st.data_editor(df, key=f"log_editor_{ss.get('log_ver', 0)}", num_rows="dynamic", hide_index=True,
                         width="stretch", height=480, disabled=["Report"],
                         column_config={"Report": st.column_config.TextColumn(
                             "Added by report", help="The date of the report that added the row (empty for older rows).")})
    ss["log_editor_out"] = out
    b1, b2 = st.columns([1, 1])
    b1.button("Save changes", type="primary", on_click=_save_log_edits, width="stretch")
    b2.download_button("Download the log (.json)", json.dumps({"_app": "site-materials-log", "entries": ss["log"]},
                                                         indent=1, ensure_ascii=False),
                       file_name="materials_log.json", mime="application/json",
                       width="stretch")

    with st.expander("Import materials from an older Word report"):
        st.caption("Reads the materials table (DATE / MATERIAL / DESCRIPTION / QUANTITY / TIME / REMARKS) from a report.")
        st.file_uploader("Word report (.docx)", type=["docx"], key="up_log_docx")
        st.radio("Import as", ["Add to the log", "Replace the log"], key="log_import_mode", horizontal=True)
        st.button("Import", on_click=_import_docx)
    with st.expander("Restore the log from a backup file"):
        st.file_uploader("Materials log file (.json)", type=["json"], key="up_log_json")
        st.button("Restore", on_click=_import_json)
