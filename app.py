import copy
import html
import json
import math
import os
import tempfile
from datetime import datetime

import pandas as pd
import streamlit as st

try:
    import solver
except ImportError:  # the app still works on the legacy engine
    solver = None

from scheduler import (
    ALLOWED_LUNCH_MINUTES,
    CUSTOM_LUNCH_RANGE,
    assessor_fill,
    set_lunch_together,
    ALLOWED_SLOT_MINUTES,
    OVERRUN_GRACE_MINUTES,
    WIDENED_SEARCH_LIMIT,
    create_excel,
    find_fastest_schedule,
    group_start_spread,
    set_lunch_enabled,
    set_lunch_minutes,
    set_slot_minutes,
)


DEFAULT_SLOT_MINUTES = 5
MAX_SCORING_MINUTES = 0  # the overrun buffer already covers scoring

# How many participants one assessor is responsible for. From 1:2 upwards every
# participant is seen by a primary AND a secondary assessor. 1:1 is its own mode:
# each participant has a dedicated assessor who stays with them all day.
ASSESSOR_RATIOS = (1, 2, 3, 4, 5)
DEFAULT_ASSESSOR_RATIO = 3


def assessors_for(participants, ratio):
    """Assessors needed to cover this many participants at the chosen ratio."""
    return max(1, math.ceil(participants / max(ratio, 1)))
PROJECTS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "dc_projects.json")

TOOL_TYPES = ["Standard", "BEI", "Group Discussion", "Case Study", "Role Play", "Custom"]
TYPE_DEFAULTS = {
    "BEI": (0, 0, 60, 10),
    "Group Discussion": (10, 60, 30, 10),
    "Case Study": (10, 90, 30, 10),
    "Role Play": (10, 30, 30, 10),
}
DEFAULT_TYPE_TIMES = (10, 15, 30, 10)

STEPS = ["1 · Setup", "2 · Tools", "3 · Review"]


def default_tool():
    return {"type": "Standard", "name": "", "instruction": 10,
            "preparation": 15, "execution": 30, "scoring": 10}


def default_config():
    return {
        "participants": 6,
        "assessor_ratio": DEFAULT_ASSESSOR_RATIO,
        "start_time": "09:30",
        "end_time": "18:00",
        "context_minutes": 30,
        "file_name": "DC_Schedule",
        "lunch_on": True,
        "lunch_minutes": 30,
        "lunch_together": False,
        "lunch_time": "13:00",
        "lunch_custom": False,
        "lunch_custom_minutes": 40,
        "lunch_from": "13:00",
        "lunch_to": "13:40",
        "same_assessor": False,
        "lunch_start": "12:00",
        "lunch_end": "16:00",
        "integration_on": False,
        "integration_minutes": 60,
        "slot_minutes": DEFAULT_SLOT_MINUTES,
        "tool_count": 2,
        "tools": [default_tool(), default_tool()],
        "secondary_tools": [],
    }


def minutes_to_slots(minutes, slot_minutes=DEFAULT_SLOT_MINUTES):
    if minutes <= 0:
        return 0
    return int(math.ceil(minutes / slot_minutes))


def parse_time(text, label):
    try:
        return datetime.strptime(str(text).strip(), "%H:%M")
    except ValueError:
        raise ValueError(f"{label} must be in HH:MM format (e.g. 09:30).")


def minute_of(dt):
    return dt.hour * 60 + dt.minute


def clock(minute):
    minute %= 24 * 60
    return f"{minute // 60:02d}:{minute % 60:02d}"


def estimate_permutations(candidate_count, assessor_count, tool_count):
    group_count = math.ceil(candidate_count / assessor_count)
    tool_orders = math.factorial(tool_count)
    priority_orders = math.factorial(group_count) if group_count <= 4 else 2
    priority_modes = 2

    # The engine searches every group's rotation when that stays quick, and
    # falls back to holding the first group fixed when it would not. Each
    # structure is also tried with two lunch strategies, and the strongest few
    # then get a lunch-placement refinement pass on top.
    lunch_strategies = 2
    priority_count = priority_orders * priority_modes

    # Each group can take its own tool order when that is affordable; otherwise
    # the engine falls back to rotations of one shared order.
    independent = (tool_orders ** group_count) * priority_count
    if independent <= WIDENED_SEARCH_LIMIT:
        return independent * lunch_strategies

    widened = tool_orders * (tool_count ** group_count) * priority_count
    if widened <= WIDENED_SEARCH_LIMIT:
        return widened * lunch_strategies
    return (tool_orders * (tool_count ** max(group_count - 1, 0))
            * priority_count * lunch_strategies)


# -----------------------
# PROJECT PERSISTENCE
# -----------------------
def load_projects():
    try:
        with open(PROJECTS_FILE, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def save_projects(projects):
    with open(PROJECTS_FILE, "w", encoding="utf-8") as handle:
        json.dump(projects, handle, indent=2)


def clear_widget_state():
    """Drop the transient widget keys so they re-seed from cfg (used on Load)."""
    for key in list(st.session_state.keys()):
        if key == "cfg" or key == "nav" or key == "project_name":
            continue
        del st.session_state[key]


# -----------------------
# SMALL WIDGET HELPERS
# cfg is the single source of truth. Each helper seeds its widget key from cfg
# once, then writes the widget value back to cfg every run. Because cfg is a
# plain (non-widget) session_state entry, it survives page navigation.
# -----------------------
def num(label, key, lo, hi, cfg, field, step=1, help=None):
    st.session_state.setdefault(key, int(cfg[field]))
    value = st.number_input(label, lo, hi, step=step, key=key, help=help)
    cfg[field] = value
    return value


def txt(label, key, cfg, field, help=None, placeholder=None):
    st.session_state.setdefault(key, str(cfg[field]))
    value = st.text_input(label, key=key, help=help, placeholder=placeholder)
    cfg[field] = value
    return value


def tog(label, key, cfg, field, help=None):
    st.session_state.setdefault(key, bool(cfg[field]))
    value = st.toggle(label, key=key, help=help)
    cfg[field] = value
    return value


# -----------------------
# VISUAL DAY PLAN
# -----------------------
def plan_rows(inputs, result, view):
    """One {slot: (css class, colour, label, tooltip)} dict per person."""
    rows = []
    if view == "participants":
        for participant in range(1, inputs["candidates"] + 1):
            cells = {}
            for slot, value in result["schedule"][participant].items():
                if not value or value == "Integration":  # integration is assessor-only
                    continue
                if value in ("Lunch", "Context Setting"):
                    label = "Lunch" if value == "Lunch" else "Context"
                    cells[slot] = (label.lower(), "", label, value)
                    continue
                tool, _, phase = value.rpartition(" ")
                assessor = result["schedule_assessors"][participant].get(slot)
                if phase == "Score":
                    cells[slot] = ("score", "", "", f"{tool}: scoring, A{assessor + 1}")
                elif phase == "Exec":
                    colour = assessor_fill(assessor).fgColor.rgb[-6:]
                    cells[slot] = ("exec", colour, f"{tool} · A{assessor + 1}",
                                   f"{tool}: execution with A{assessor + 1}")
                else:
                    cells[slot] = ("prep", "", tool, f"{tool}: instructions and preparation")
            rows.append((f"P{participant}", cells))
        return rows

    integration = {slot for slots in result["schedule"].values()
                   for slot, value in slots.items() if value == "Integration"}
    for assessor in range(inputs["assessors"]):
        colour = assessor_fill(assessor).fgColor.rgb[-6:]
        cells = {slot: ("integration", "", "Integration", "Integration") for slot in integration}
        for slot, value in result["assessor_busy"][assessor].items():
            if value == "Lunch":
                cells[slot] = ("lunch", "", "Lunch", "Lunch")
        for participant, slots in result["schedule_assessors"].items():
            for slot, owner in slots.items():
                if owner != assessor:
                    continue
                tool, _, phase = result["schedule"][participant][slot].rpartition(" ")
                if phase == "Exec":
                    cells[slot] = ("exec", colour, f"P{participant} · {tool}",
                                   f"P{participant}, {tool}: execution")
                else:
                    cells[slot] = ("score", "", "", f"P{participant}, {tool}: scoring")
        rows.append((f"A{assessor + 1}", cells))
    return rows


def day_plan(inputs, result, view):
    """The schedule as a horizontal timeline, one row per person."""
    per_day = inputs["slots_per_day"]
    slot_minutes = int(st.session_state.cfg["slot_minutes"])
    rows = plan_rows(inputs, result, view)
    parts = []

    for day in range(result.get("total_days", 1)):
        first = day * per_day
        used = [slot - first for _, cells in rows for slot in cells if first <= slot < first + per_day]
        if not used:
            continue
        length = max(used) + 1
        if result.get("total_days", 1) > 1:
            parts.append(f'<p class="plan-day">Day {day + 1}</p>')

        ticks = []
        begin = inputs["start_minute"]
        for minute in range(-(-begin // 60) * 60, begin + length * slot_minutes + 1, 60):
            left = (minute - begin) / (length * slot_minutes) * 100
            ticks.append(f'<i style="left:{left:.3f}%"><em>{clock(minute)}</em></i>')
        grid = "".join(ticks)

        body = []
        for name, cells in rows:
            blocks, slot = [], 0
            while slot < length:
                cell = cells.get(first + slot)
                end = slot + 1
                while end < length and cells.get(first + end) == cell:
                    end += 1
                if cell:
                    kind, colour, label, tip = cell
                    span = f"{clock(begin + slot * slot_minutes)}–{clock(begin + end * slot_minutes)}"
                    fill = f"background:#{colour};" if colour else ""
                    blocks.append(
                        f'<div class="b {kind}" title="{html.escape(tip)} ({span})" style="{fill}'
                        f'left:{slot / length * 100:.3f}%;width:{(end - slot) / length * 100:.3f}%">'
                        f"{html.escape(label)}</div>")
                slot = end
            body.append(f'<div class="plan-row"><b>{name}</b><div class="track">{"".join(blocks)}</div></div>')

        parts.append(f'<div class="plan-row axis"><b></b><div class="track">{grid}</div></div>' + "".join(body))

    key = "" if view == "assessors" else '<span><u class="prep"></u>Instructions and preparation</span>'
    legend = (f'<div class="legend">{key}<span><u class="exec"></u>Execution, coloured by assessor</span>'
              '<span><u class="score"></u>Scoring</span><span><u class="lunch"></u>Lunch</span></div>')
    return f'<div class="plan"><div class="plan-inner">{"".join(parts)}</div></div>{legend}'


# -----------------------
# PAGE CONFIG + THEME
# -----------------------
st.set_page_config(page_title="DC Scheduler", layout="wide", page_icon=":material/calendar_month:")

st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@400;500;600;700&display=swap');
:root { --navy:#12304a; --blue:#1f4e78; --ink:#16232f; --muted:#566473; --line:#dde2e8; --canvas:#f3f5f7; }

.stApp { background:var(--canvas); }
.stApp, .stApp p, .stApp label, .stApp input, .stApp button, .stApp h1, .stApp h2, .stApp h3,
.stApp [data-baseweb="select"], .facts, .plan, .legend, .dayline { font-family:'Montserrat', 'Segoe UI', sans-serif; }
.block-container { padding-top:2.6rem; max-width:1240px; }
h1, h2, h3 { color:var(--ink); }
[data-testid="stCaptionContainer"] { opacity:1; }
[data-testid="stCaptionContainer"] p { color:var(--muted); opacity:1; }
.stApp h3 { font-size:1.12rem; font-weight:600; padding:.1rem 0 .3rem; }

.masthead { border-bottom:1px solid var(--line); padding-bottom:18px; margin-bottom:10px; }
.masthead h1 { font-size:1.75rem; font-weight:700; padding:0; color:var(--navy); }
.masthead p { margin:4px 0 0; color:var(--muted); }

[data-testid="stSidebar"] { background:var(--navy); border-right:0; }
[data-testid="stSidebar"] p, [data-testid="stSidebar"] label, [data-testid="stSidebar"] h3,
[data-testid="stSidebar"] [data-testid="stIconMaterial"] { color:#e6edf4; }
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p { color:#b3c3d2; }
[data-testid="stSidebar"] hr { border-color:#2b4a66; }
.st-key-nav [role="radiogroup"] { gap:4px; width:100%; align-items:stretch; }
.st-key-nav, .st-key-nav div:not(label *) { width:100%; }
.st-key-nav label { width:100%; padding:10px 14px; border-radius:8px; margin:0; }
.st-key-nav label:hover { background:#1c4262; }
.st-key-nav label:has(input:checked) { background:#fff; }
.st-key-nav label:has(input:checked) p { color:var(--navy); font-weight:600; }

[data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"]),
.stApp [class*="st-key-card"] { background:#fff; border-color:var(--line); border-radius:12px; }
.stApp [class*="st-key-card"] { padding:20px 24px; }

.stButton button, .stDownloadButton button {
    border-radius:8px; min-height:2.9rem; font-weight:600; border:1px solid #c5ced8;
    background:#fff; color:var(--navy);
}
.stButton button:hover { border-color:var(--blue); color:var(--blue); }
.stButton button[kind="primary"], .stDownloadButton button {
    background:var(--blue); border-color:var(--blue); color:#fff;
}
.stButton button[kind="primary"]:hover, .stDownloadButton button:hover {
    background:var(--navy); border-color:var(--navy); color:#fff;
}
.stButton button[kind="primary"] p, .stDownloadButton button p { color:#fff; }
.stButton button:focus-visible, .stDownloadButton button:focus-visible { outline:3px solid #8fb6d9; outline-offset:2px; }
[data-testid="stSidebar"] .stButton button { background:transparent; border-color:#5d7b96; }
[data-testid="stSidebar"] .stButton button:hover { background:#1c4262; border-color:#fff; }

[data-testid="stMetricValue"] { font-size:1.6rem; font-weight:600; color:var(--navy); font-variant-numeric:tabular-nums; }

.dayline { display:flex; flex-wrap:wrap; gap:10px 36px; padding:4px 2px 10px; }
.dayline span { color:var(--muted); font-size:.86rem; }
.dayline b { display:block; color:var(--navy); font-size:1.1rem; font-weight:600; font-variant-numeric:tabular-nums; }

.facts { display:grid; grid-template-columns:repeat(3, minmax(0,1fr)); gap:16px 28px; background:#fff;
    border:1px solid var(--line); border-radius:12px; padding:20px 24px; margin-bottom:8px; }
.facts span { display:block; color:var(--muted); font-size:.82rem; }
.facts b { color:var(--ink); font-weight:600; overflow-wrap:anywhere; }

.plan { background:#fff; border:1px solid var(--line); border-radius:12px; padding:14px 18px; overflow-x:auto; }
.plan-inner { min-width:860px; padding-right:22px; }
.plan-row { display:flex; align-items:center; height:36px; }
.plan-row > b { width:44px; flex:none; font-size:.84rem; color:var(--navy); }
.track { position:relative; flex:1; height:28px; background:#f7f8fa; border-radius:4px; }
.axis { height:26px; } .axis .track { background:none; }
.axis i { position:absolute; bottom:2px; }
.axis em { position:absolute; bottom:0; transform:translateX(-50%); font-style:normal; font-size:.76rem;
    color:var(--muted); font-variant-numeric:tabular-nums; }
.b { position:absolute; top:0; height:28px; line-height:28px; padding:0 6px; font-size:.75rem; font-weight:500;
    color:#16232f; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; border-radius:3px;
    box-shadow:inset 0 0 0 1px #fff; box-sizing:border-box; }
.context { background:#d5dde5; } .prep { background:#e6edf4; } .score { background:#aeb8c2; }
.lunch { background:#fff; box-shadow:inset 0 0 0 1px #aeb8c2; } .integration { background:#12304a; color:#fff; }
.plan-day { font-weight:600; margin:10px 0 0; }
.legend { display:flex; flex-wrap:wrap; gap:8px 22px; padding:10px 2px; font-size:.82rem; color:var(--muted); }
.legend u { display:inline-block; width:14px; height:14px; border-radius:3px; margin-right:7px; vertical-align:-2px; }
.legend .exec { background:linear-gradient(90deg,#FFE070 50%,#9DC3E6 50%); }
@media (max-width:760px) { .facts { grid-template-columns:1fr; } }
</style>
""",
    unsafe_allow_html=True,
)

# -----------------------
# STATE BOOTSTRAP
# -----------------------
if "cfg" not in st.session_state:
    st.session_state.cfg = default_config()

if "_pending_project" in st.session_state:
    loaded = st.session_state.pop("_pending_project")
    merged = default_config()
    merged.update(loaded)
    merged["tools"] = [dict(default_tool(), **t) for t in loaded.get("tools", merged["tools"])]
    merged["tool_count"] = len(merged["tools"]) or merged["tool_count"]

    # Projects saved before ratios existed stored a plain assessor count. Read
    # the ratio back out of it so an old project opens as the DC it actually was.
    if "assessor_ratio" not in loaded and loaded.get("assessors"):
        implied = round(int(loaded["participants"]) / int(loaded["assessors"]))
        merged["assessor_ratio"] = min(ASSESSOR_RATIOS[1:], key=lambda r: abs(r - implied))
    merged.pop("assessors", None)
    st.session_state.cfg = merged
    clear_widget_state()

if "_goto" in st.session_state:
    st.session_state["nav"] = st.session_state.pop("_goto")

cfg = st.session_state.cfg

st.markdown(
    '<div class="masthead"><h1>Development Centre Scheduler</h1>'
    '<p>Build assessor and participant day plans. Your entries are kept as you move between steps.</p></div>',
    unsafe_allow_html=True,
)

# -----------------------
# SIDEBAR: NAV + PROJECTS
# -----------------------
step = st.sidebar.radio("Steps", STEPS, key="nav", label_visibility="collapsed")

st.sidebar.markdown("---")
st.sidebar.markdown("### Projects")
st.sidebar.caption("Save a design once, reload it later, change only the numbers.")

projects = load_projects()
st.sidebar.text_input("Project name", key="project_name", placeholder="e.g. Project Name DC Date")
if st.sidebar.button("Save project", use_container_width=True):
    name = (st.session_state.get("project_name") or "").strip()
    if not name:
        st.sidebar.error("Enter a project name first.")
    else:
        projects[name] = copy.deepcopy(cfg)
        save_projects(projects)
        st.sidebar.success(f"Saved '{name}' with all {cfg['tool_count']} tool(s) and settings.")

if projects:
    chosen = st.sidebar.selectbox("Load a saved project", ["—"] + sorted(projects.keys()))
    cload, cdel = st.sidebar.columns(2)
    if cload.button("Load", use_container_width=True) and chosen != "—":
        st.session_state["_pending_project"] = copy.deepcopy(projects[chosen])
        st.rerun()
    if cdel.button("Delete", use_container_width=True) and chosen != "—":
        projects.pop(chosen, None)
        save_projects(projects)
        st.rerun()
else:
    st.sidebar.caption("No saved projects yet.")

# =======================================================
# STEP 1: SETUP
# =======================================================
if step == "1 · Setup":
    with st.container(border=True, key="card_1"):
        st.markdown("### Basic configuration")
        st.caption("No confidential or personal data is needed here.")
        c1, c2, c3 = st.columns(3)
        with c1:
            num("Participants", "participants", 1, 50, cfg, "participants")

            # The assessor count follows from the ratio rather than being typed in,
            # so the two can never disagree.
            st.session_state.setdefault("assessor_ratio", int(cfg["assessor_ratio"]))
            cfg["assessor_ratio"] = st.selectbox(
                "Assessor ratio",
                ASSESSOR_RATIOS,
                key="assessor_ratio",
                format_func=lambda value: f"1 : {value}",
                help="How many participants one assessor is responsible for. "
                     "The number of assessors needed follows from this.",
            )
            needed = assessors_for(int(cfg["participants"]), int(cfg["assessor_ratio"]))
            st.caption(f"**Assessors required: {needed}** "
                       f"({cfg['participants']} participants at 1:{cfg['assessor_ratio']})")
        with c2:
            txt("Start time", "start_time", cfg, "start_time", help="When the DC day begins (HH:MM).")
            txt("End time (before integration)", "end_time", cfg, "end_time",
                help="When the ASSESSMENTS end. Integration, if on, runs AFTER this — End time is not "
                     "the end of the day.")
        with c3:
            num("Context setting (mins)", "context_minutes", 0, 120, cfg, "context_minutes")
            txt("Output file name", "file_name", cfg, "file_name")

        if int(cfg["assessor_ratio"]) == 1:
            st.caption("At 1 : 1 each participant has their own assessor, who runs every "
                       "exercise with them.")
        else:
            tog("Same assessor all day", "same_assessor", cfg, "same_assessor",
                help="On: each participant stays with one assessor for every exercise. "
                     "Off: each participant is seen by a primary and a secondary assessor.")

    with st.container(border=True, key="card_2"):
        st.markdown("### Lunch")
        lunch_on = tog("Break for lunch", "lunch_on", cfg, "lunch_on")

        if lunch_on:
            st.session_state.setdefault(
                "lunch_length", "custom" if cfg["lunch_custom"] else int(cfg["lunch_minutes"]))
            length = st.radio(
                "Lunch length",
                (*ALLOWED_LUNCH_MINUTES, "custom"),
                key="lunch_length",
                horizontal=True,
                format_func=lambda value: "Type my own" if value == "custom" else f"{value} minutes",
            )
            custom = cfg["lunch_custom"] = length == "custom"
            if not custom:
                cfg["lunch_minutes"] = length
            together = tog("Everyone breaks together", "lunch_together", cfg, "lunch_together")

            if together:
                st.caption("Every participant and assessor stops at the same moment, and the rest "
                           "of the day is built around it. If a packed day no longer fits, move "
                           "the time or let groups stagger.")
                if custom:
                    lc1, lc2 = st.columns(2)
                    with lc1:
                        txt("Lunch from", "lunch_from", cfg, "lunch_from", help="HH:MM")
                    with lc2:
                        txt("Lunch to", "lunch_to", cfg, "lunch_to", help="HH:MM")
                else:
                    txt("Lunch time", "lunch_time", cfg, "lunch_time")
            else:
                st.caption("One break is placed inside the window below. Groups may stagger, so "
                           "one preps while the others eat.")
                columns = st.columns(3 if custom else 2)
                with columns[0]:
                    txt("Window start", "lunch_start", cfg, "lunch_start")
                with columns[1]:
                    txt("Window end", "lunch_end", cfg, "lunch_end")
                if custom:
                    with columns[2]:
                        num("Lunch length (mins)", "lunch_custom_minutes", *CUSTOM_LUNCH_RANGE,
                            cfg, "lunch_custom_minutes", step=5)
        else:
            st.caption("No lunch break is scheduled — the day runs straight through and the Assessor "
                       "Lunches sheet is left out of the workbook.")

    with st.container(border=True, key="card_3"):
        st.markdown("### Integration")
        st.caption("An all-hands session that runs straight after the assessments — its minutes are added "
                   "after End time, on the same day.")
        ic1, ic2 = st.columns([1.3, 1])
        with ic1:
            tog("Add an integration session at the end", "integration_on", cfg, "integration_on")
        with ic2:
            num("Duration (mins)", "integration_minutes", 0, 240, cfg, "integration_minutes", step=5)

    with st.container(border=True, key="card_4"):
        st.markdown("### Time slot size")
        st.caption("How finely the day is divided. 5 minutes gives the tightest schedule; 10 or 15 "
                   "give rounder, easier-to-read times at the cost of a little padding, and solve faster.")
        st.session_state.setdefault("slot_minutes", int(cfg["slot_minutes"]))
        cfg["slot_minutes"] = st.radio(
            "Slot size",
            ALLOWED_SLOT_MINUTES,
            key="slot_minutes",
            horizontal=True,
            format_func=lambda value: f"{value} minutes",
            label_visibility="collapsed",
        )

    # Live day timeline
    try:
        s = minute_of(parse_time(cfg["start_time"], "Start"))
        e = minute_of(parse_time(cfg["end_time"], "End"))
        integ = int(cfg["integration_minutes"]) if cfg["integration_on"] else 0
        marks = [("Day starts", clock(s)), ("Assessments end by", clock(e))]
        if integ:
            marks.append(("Integration, after assessments", f"{integ} min"))
        st.markdown('<div class="dayline">' + "".join(
            f"<span>{label}<b>{value}</b></span>" for label, value in marks) + "</div>",
            unsafe_allow_html=True)
    except ValueError:
        pass

    st.write("")
    if st.button("Continue to Tools", type="primary", use_container_width=True):
        st.session_state["_goto"] = "2 · Tools"
        st.rerun()

# =======================================================
# STEP 2: TOOLS
# =======================================================
elif step == "2 · Tools":
    with st.container(border=True, key="card_5"):
        st.markdown("### Assessment tools")
        st.caption("Define each tool's type and phase timings. Choosing a type pre-fills typical timings — "
                   "override any of them.")
        new_count = num("Number of tools", "tool_count", 1, 10, cfg, "tool_count")

    # Keep the tools list in sync with the count.
    tools = cfg["tools"]
    while len(tools) < new_count:
        tools.append(default_tool())
    while len(tools) > new_count:
        tools.pop()

    tool_names = []
    for i in range(new_count):
        tool = tools[i]
        with st.container(border=True, key=f"card_tool_{i}"):
            st.markdown(f"**Tool {i + 1}**")

            type_key = f"t{i}_type"
            st.session_state.setdefault(type_key, tool.get("type", "Standard"))
            top = st.columns([1, 1.4])
            new_type = top[0].selectbox("Type", TOOL_TYPES, key=type_key)

            # When the type changes, refresh phase timings to that type's defaults
            # by resetting the phase widget keys BEFORE those widgets render.
            if new_type != tool.get("type"):
                d = TYPE_DEFAULTS.get(new_type, DEFAULT_TYPE_TIMES)
                st.session_state[f"t{i}_instr"] = d[0]
                st.session_state[f"t{i}_prep"] = d[1]
                st.session_state[f"t{i}_exec"] = d[2]
                st.session_state[f"t{i}_score"] = d[3]
                tool["instruction"], tool["preparation"], tool["execution"], tool["scoring"] = d
            tool["type"] = new_type

            st.session_state.setdefault(f"t{i}_name", tool.get("name", ""))
            tool["name"] = top[1].text_input("Exercise name", key=f"t{i}_name", placeholder=new_type)

            c1, c2, c3, c4 = st.columns(4)
            st.session_state.setdefault(f"t{i}_instr", int(tool["instruction"]))
            st.session_state.setdefault(f"t{i}_prep", int(tool["preparation"]))
            st.session_state.setdefault(f"t{i}_exec", int(tool["execution"]))
            st.session_state.setdefault(f"t{i}_score", int(tool["scoring"]))
            tool["instruction"] = c1.number_input("Instruction", 0, 180, key=f"t{i}_instr")
            tool["preparation"] = c2.number_input("Preparation", 0, 240, key=f"t{i}_prep")
            tool["execution"] = c3.number_input("Execution", 0, 240, key=f"t{i}_exec")
            tool["scoring"] = c4.number_input("Scoring", 0, 120, key=f"t{i}_score")

        tool_names.append(tool["name"] or new_type)

    with st.container(border=True, key="card_7"):
        st.markdown("### Assessor mapping")
        if int(cfg["assessor_ratio"]) == 1 or cfg.get("same_assessor"):
            st.caption("Each participant keeps the same assessor for every exercise, so there is "
                       "nothing to map.")
        else:
            st.caption("Leave empty for automatic mapping. To set it by hand, pick the tools the SECONDARY "
                       "assessor runs; everything else goes to the primary. The rule of thumb is that the "
                       "primary does more tools.")
            valid = [n for n in st.session_state.get("secondary_tools", cfg.get("secondary_tools", []))
                     if n in tool_names]
            st.session_state["secondary_tools"] = valid
            cfg["secondary_tools"] = st.multiselect(
                "Tools run by the secondary assessor", options=tool_names, key="secondary_tools"
            )

    nav1, nav2 = st.columns(2)
    if nav1.button("Back to Setup", use_container_width=True):
        st.session_state["_goto"] = "1 · Setup"
        st.rerun()
    if nav2.button("Continue to Review", type="primary", use_container_width=True):
        st.session_state["_goto"] = "3 · Review"
        st.rerun()

# =======================================================
# STEP 3: REVIEW
# =======================================================
elif step == "3 · Review":
    st.markdown("### Review and generate")

    try:
        start_dt = parse_time(cfg["start_time"], "Start time")
        end_dt = parse_time(cfg["end_time"], "End time")
        if start_dt >= end_dt:
            st.error("End time must be after start time.")
            st.stop()

        lunch_on = bool(cfg.get("lunch_on", True))
        lunch_custom = lunch_on and bool(cfg.get("lunch_custom", False))
        lunch_together = lunch_on and bool(cfg.get("lunch_together", False))
        slot_minutes = int(cfg.get("slot_minutes", DEFAULT_SLOT_MINUTES))
        lunch_minutes = int(cfg["lunch_custom_minutes"] if lunch_custom else cfg["lunch_minutes"])

        if lunch_together:
            # A shared lunch is a window exactly one lunch wide: there is only
            # one start the engines can choose, so everyone lands on it.
            if lunch_custom:
                lunch_window_start = minute_of(parse_time(cfg["lunch_from"], "Lunch from"))
                lunch_window_end = minute_of(parse_time(cfg["lunch_to"], "Lunch to"))
                lunch_minutes = lunch_window_end - lunch_window_start
                if lunch_minutes <= 0:
                    st.error("Lunch to must be later than Lunch from.")
                    st.stop()
            else:
                lunch_window_start = minute_of(parse_time(cfg["lunch_time"], "Lunch time"))
                lunch_window_end = lunch_window_start + lunch_minutes

            # Rounded the same way the engine rounds it, so a lunch that starts
            # the moment context setting ends is allowed.
            earliest = minute_of(start_dt) + minutes_to_slots(
                cfg["context_minutes"], slot_minutes) * slot_minutes
            if lunch_window_start < earliest:
                st.error(f"Lunch cannot start before {clock(earliest)}, when context setting ends.")
                st.stop()
            if lunch_window_end > minute_of(end_dt):
                st.error(f"A {lunch_minutes}-minute lunch at {clock(lunch_window_start)} would run "
                         f"past End time. Move it earlier or shorten it.")
                st.stop()
            if ((lunch_window_start - minute_of(start_dt)) % slot_minutes
                    or lunch_minutes % slot_minutes):
                st.error(f"Lunch {clock(lunch_window_start)}–{clock(lunch_window_end)} does not line "
                         f"up with {slot_minutes}-minute slots counted from {clock(minute_of(start_dt))}. "
                         f"Adjust the times, or pick a smaller slot size in Setup.")
                st.stop()
        else:
            lunch_window_start = minute_of(parse_time(cfg["lunch_start"], "Lunch window start"))
            lunch_window_end = minute_of(parse_time(cfg["lunch_end"], "Lunch window end"))
            if lunch_on and lunch_window_end - lunch_window_start < lunch_minutes:
                st.error(f"The lunch window must be at least {lunch_minutes} minutes wide to fit a "
                         f"{lunch_minutes}-minute lunch.")
                st.stop()
            if lunch_custom and lunch_minutes % slot_minutes:
                st.error(f"A {lunch_minutes}-minute lunch does not divide into {slot_minutes}-minute "
                         f"slots. Adjust the length, or pick a smaller slot size in Setup.")
                st.stop()

        # Apply the chosen granularity before anything is converted to slots.
        set_slot_minutes(slot_minutes)
        set_lunch_enabled(lunch_on)
        set_lunch_together(lunch_together)
        if lunch_on:
            set_lunch_minutes(lunch_minutes)

        tool_count = int(cfg["tool_count"])
        tools = []
        for i in range(tool_count):
            t = cfg["tools"][i]
            name = t["name"] or t["type"]
            instr, prep = t["instruction"], t["preparation"]
            exe, score = t["execution"], t["scoring"]
            tools.append({
                "index": i, "name": name,
                "instruction_slots": minutes_to_slots(instr, slot_minutes),
                "preparation_slots": minutes_to_slots(prep, slot_minutes),
                "execution_slots": minutes_to_slots(exe, slot_minutes),
                "scoring_slots": minutes_to_slots(score, slot_minutes),
                "instruction_minutes": minutes_to_slots(instr, slot_minutes) * slot_minutes,
                "preparation_minutes": minutes_to_slots(prep, slot_minutes) * slot_minutes,
                "execution_minutes": minutes_to_slots(exe, slot_minutes) * slot_minutes,
                "scoring_minutes": minutes_to_slots(score, slot_minutes) * slot_minutes,
            })

        candidates = int(cfg["participants"])
        ratio = int(cfg.get("assessor_ratio", DEFAULT_ASSESSOR_RATIO))
        assessors = assessors_for(candidates, ratio)
        start_minute = minute_of(start_dt)
        end_minute = minute_of(end_dt)
        integration_minutes = int(cfg["integration_minutes"]) if cfg["integration_on"] else 0
        same_assessor = ratio == 1 or bool(cfg.get("same_assessor", False))
        secondary_tools = [] if same_assessor else [
            t["name"] for t in tools if t["name"] in cfg.get("secondary_tools", [])]

        inputs = {
            "candidates": candidates, "assessors": assessors,
            "start_time": start_dt, "end_time": end_dt,
            "start_minute": start_minute, "end_minute": end_minute,
            # The rendered day leaves room for the overrun grace, a trailing scoring
            # phase, and the integration that follows, so a long day is not split
            # into two just because its last minutes run past End time.
            # Round the rendered day UP: with a coarse slot size the last partial
            # slot was dropped, so a schedule finishing inside it was reported as
            # a phantom Day 2 with nothing on it.
            "slots_per_day": -(-(end_minute + OVERRUN_GRACE_MINUTES + MAX_SCORING_MINUTES
                                 + integration_minutes - start_minute) // slot_minutes),
            "assessment_slots_per_day": (end_minute - start_minute) // slot_minutes,
            "context_slots": minutes_to_slots(cfg["context_minutes"], slot_minutes),
            "context_minutes": minutes_to_slots(cfg["context_minutes"], slot_minutes) * slot_minutes,
            "tools": tools,
            "assessor_names": [""] * assessors,
            "participant_names": [""] * candidates,
            "lunch_on": lunch_on,
            "lunch_minutes": lunch_minutes if lunch_on else 0,
            "lunch_together": lunch_together,
            "lunch_window_start_minute": lunch_window_start,
            "lunch_window_end_minute": lunch_window_end,
            "integration_minutes": integration_minutes,
            "secondary_tools": secondary_tools,
        }
        if same_assessor:
            inputs["same_assessor"] = True
            inputs["assessor_ratio"] = ratio

        if not lunch_on:
            lunch_card = "Off"
        elif lunch_together:
            lunch_card = f"{lunch_minutes} min, all together {clock(lunch_window_start)}–{clock(lunch_window_end)}"
        else:
            lunch_card = f'{lunch_minutes} min, {cfg["lunch_start"]}–{cfg["lunch_end"]}'

        permutation_count = estimate_permutations(candidates, assessors, tool_count)
        if same_assessor:
            mapping_note = "Same assessor all day"
        elif secondary_tools:
            mapping_note = "Manual, secondary runs " + ", ".join(secondary_tools)
        else:
            mapping_note = "Automatic"

        m1, m2, m3 = st.columns(3)
        m1.metric("Combinations checked", f"{permutation_count:,}")
        m2.metric("Assessments end", clock(end_minute))
        m3.metric("Integration", f"{integration_minutes} min" if integration_minutes else "Off")

        facts = [
            ("Participants", candidates),
            ("Assessors", f"{assessors} (1 : {ratio})"),
            ("Mapping", mapping_note),
            ("Lunch", lunch_card),
            ("Exercises", ", ".join(t["name"] for t in tools)),
            ("Slot size", f"{slot_minutes} min"),
        ]
        st.markdown(
            '<div class="facts">' + "".join(
                f"<div><span>{label}</span><b>{html.escape(str(value))}</b></div>"
                for label, value in facts) + "</div>",
            unsafe_allow_html=True,
        )

        with st.expander("Inspect the raw input the engine will receive"):
            st.write(inputs)

        # A schedule the user is looking at is remembered so "another option"
        # can rule it out and return a genuinely different arrangement.
        st.session_state.setdefault("shown_schedules", [])
        st.session_state.setdefault("option_number", 0)

        signature = json.dumps(inputs, default=str, sort_keys=True)
        if st.session_state.get("preview_signature") != signature:
            st.session_state["preview_signature"] = signature
            st.session_state.pop("preview", None)
            st.session_state["shown_schedules"] = []
            st.session_state["option_number"] = 0

        def build_preview(alternative):
            """Solve and stash a schedule for display. Returns an error string."""
            excluded = st.session_state["shown_schedules"] if alternative else []

            if alternative and solver is None:
                return "Alternative schedules need the solver, which is not available here."

            try:
                if alternative:
                    best_inputs, result = solver.solve_schedule(inputs, excluded=excluded)
                else:
                    st.session_state["shown_schedules"] = []
                    st.session_state["option_number"] = 0
                    best_inputs, result = find_fastest_schedule(inputs)
            except ValueError as error:
                return str(error)

            key = result.get("solution_key")
            if key is not None:
                st.session_state["shown_schedules"].append(key)
            st.session_state["option_number"] += 1
            st.session_state["preview"] = (best_inputs, result)
            return None

        col1, col2, col3 = st.columns(3)

        with col1:
            if st.button("Preview schedule", type="primary", use_container_width=True):
                with st.status("Working out the best schedule…", expanded=False):
                    problem = build_preview(alternative=False)
                if problem:
                    st.error(problem)

        with col2:
            if st.button("Another option", use_container_width=True,
                         help="A different arrangement of the same day."):
                with st.status("Looking for a different arrangement…", expanded=False):
                    problem = build_preview(alternative=True)
                if problem:
                    st.info(problem)

        if st.session_state.get("preview"):
            best_inputs, result = st.session_state["preview"]

            last = max(
                (s for c in result["schedule"] for s, v in result["schedule"][c].items()
                 if v and v != "Integration"),
                default=0,
            )
            per_day = best_inputs["slots_per_day"]
            finish = clock(best_inputs["start_minute"] + ((last + 1) % per_day) * slot_minutes)
            spread = group_start_spread(result, best_inputs) * slot_minutes

            s1, s2, s3 = st.columns(3)
            s1.metric("Option", st.session_state["option_number"])
            s2.metric("Groups start within", f"{spread} min")
            s3.metric("Assessments end", finish)

            include_day = result.get("total_days", 1) > 1
            rows = []
            for slot in range(result["max_slot"]):
                local = slot % per_day
                day = slot // per_day
                minute = best_inputs["start_minute"] + local * slot_minutes
                label = clock(minute)
                if include_day:
                    label = f"Day {day + 1} {label}"
                row = {"Time": label}
                for c in range(1, candidates + 1):
                    row[f"P{c}"] = result["schedule"][c].get(slot, "")
                rows.append(row)
            by_participant, by_assessor, as_table = st.tabs(["Participants", "Assessors", "Table"])
            with by_participant:
                st.markdown(day_plan(best_inputs, result, "participants"), unsafe_allow_html=True)
            with by_assessor:
                st.markdown(day_plan(best_inputs, result, "assessors"), unsafe_allow_html=True)
            with as_table:
                st.dataframe(pd.DataFrame(rows), use_container_width=True, height=460)
            st.caption("Use 'Another option' to see a different arrangement, then "
                       "generate the Excel when one looks right.")

        with col3:
            if st.button("Generate Excel", use_container_width=True):
                with st.status("Building the workbook…", expanded=True) as status:
                    # Export exactly the option on screen; only solve afresh if
                    # nothing has been previewed yet.
                    if st.session_state.get("preview"):
                        best_inputs, result = st.session_state["preview"]
                        st.write("Using the option shown above.")
                    else:
                        best_inputs, result = find_fastest_schedule(inputs)
                    st.write("Writing sheets…")
                    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
                        path = tmp.name
                    create_excel(best_inputs, result, path)
                    status.update(label="Excel ready", state="complete", expanded=False)
                with open(path, "rb") as handle:
                    file_bytes = handle.read()
                os.remove(path)
                file_name = cfg.get("file_name") or "DC_Schedule"
                spread = group_start_spread(result, best_inputs) * slot_minutes
                st.success(
                    f"Done — {result['total_days']} day(s), all groups start within "
                    f"{spread} minutes of each other."
                )
                st.download_button(
                    "Download Excel", data=file_bytes, file_name=f"{file_name}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

        if st.button("Back to Tools", use_container_width=True):
            st.session_state["_goto"] = "2 · Tools"
            st.rerun()

    except ValueError as error:
        st.error(str(error))
    except Exception as error:  # surface engine errors to the user
        st.error(str(error))
