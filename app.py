"""
TechnoSport Brand Studio - Photo / Video Shoot Dashboard (Streamlit)

Run locally:   streamlit run app.py
Data source (first one found is used):
  1. File uploaded in the sidebar ("Use a different file")
  2. Google Drive / Sheets file set in .streamlit/secrets.toml  ([sheet] file_id = ...)
  3. TRACKER_FILE environment variable, or the first .xlsx in the data/ folder
"""
from __future__ import annotations

import hmac
import html
import io
import os
import re
from datetime import date as date_cls, datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st

import charts
import tracker as tk

IST = ZoneInfo("Asia/Kolkata")
APP_DIR = Path(__file__).parent

# Steps whose TAT clock starts at the SHOOT date instead of the inward date (Photo Shoot).
#   Inward -> Shoot (per SKU) · Shoot -> Master Poster (per style) · Shoot -> PDF (per style)
#   Shoot -> MT Catalog Image (per SKU)
SHOOT_START_LABELS = {"master poster", "pdf", "mt catalog image"}


def _force_shoot_start() -> None:
    """Set start = 'shoot' on the Photo Shoot TAT rules listed above.
    Safe: if the tracker config can't be changed, the app keeps running as before."""
    import dataclasses
    for name, c in list(tk.TRACKERS.items()):
        if "photo" not in str(name).lower():
            continue
        try:
            rules, changed = [], False
            for r in c.tat:
                if str(c.label(r.deliverable)).strip().lower() in SHOOT_START_LABELS and r.start != "shoot":
                    try:
                        r = dataclasses.replace(r, start="shoot")
                    except TypeError:
                        object.__setattr__(r, "start", "shoot")
                    changed = True
                rules.append(r)
            if not changed:
                continue
            rules = tuple(rules) if isinstance(c.tat, tuple) else rules
            try:
                tk.TRACKERS[name] = dataclasses.replace(c, tat=rules)
            except TypeError:
                object.__setattr__(c, "tat", rules)
        except Exception:
            pass


_force_shoot_start()

# Budget DPT decides which deliverables a Photo Shoot SKU needs:
#   GT only -> Master Poster + PDF · MT only -> MT catalog Image · GT + MT (or blank) -> all three
# Video Shoot: GT only -> GT Videos · MT only -> MT Videos · GT + MT (or blank) -> both
BUDGET_NEEDS = {
    "photo": (("GT", ("Master Poster", "PDF")), ("MT", ("MT catalog Image",))),
    "video": (("GT", ("GT Videos",)), ("MT", ("MT Videos",))),
}
STEP_NEEDS = {  # TAT step key -> budget token, per tracker
    "photo shoot": {"poster": "GT", "pdf": "GT", "mt": "MT"},
    "video shoot": {"gt": "GT", "mt": "MT"},
}


def _set_budget_rule() -> None:
    import dataclasses
    for name, c in list(tk.TRACKERS.items()):
        kind = next((k for k in BUDGET_NEEDS if k in str(name).lower()), None)
        if kind is None:
            continue
        try:
            tk.TRACKERS[name] = dataclasses.replace(c, required_by_budget=BUDGET_NEEDS[kind])
        except Exception:
            pass


_set_budget_rule()

st.set_page_config(page_title="Brand Studio · Shoot Dashboard", page_icon="📸", layout="wide",
                   initial_sidebar_state="auto")

# ---------------------------------------------------------------------------
# Styling
# ---------------------------------------------------------------------------
st.html(f"""
<style>
  .block-container {{ padding-top: 1.4rem; padding-bottom: 3rem; max-width: 1440px; }}
  .ts-header {{ background: {charts.NAVY}; border-radius: 14px; padding: 18px 24px;
               border-bottom: 4px solid {charts.ORANGE}; display: flex; justify-content: space-between;
               align-items: flex-end; flex-wrap: wrap; gap: 10px 24px; margin-bottom: 14px; }}
  .ts-eyebrow {{ color: #F7B08F; font-size: .78rem; letter-spacing: .08em; text-transform: uppercase; font-weight: 600; }}
  .ts-header h1 {{ color: #FFFFFF; font-size: 1.6rem; font-weight: 650; margin: 2px 0 0; padding: 0; line-height: 1.25; }}
  .ts-meta {{ color: #C9D6EA; font-size: .82rem; text-align: right; line-height: 1.5; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); gap: 12px; margin: 4px 0 16px; }}
  @media (max-width: 900px) {{ .kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)) !important; }} }}
  .kpi {{ background: #FFFFFF; border: 1px solid rgba(11,37,69,.10); border-radius: 12px; padding: 14px 16px; }}
  .kpi .label {{ color: {charts.INK_2}; font-size: .8rem; font-weight: 500; }}
  .kpi .value {{ color: {charts.NAVY}; font-size: 1.65rem; font-weight: 650; line-height: 1.25; margin-top: 2px; }}
  .kpi .note {{ color: {charts.INK_MUTED}; font-size: .76rem; margin-top: 2px; }}
  .kpi-section {{ color: {charts.NAVY}; font-weight: 650; font-size: .9rem; margin: 6px 0 6px; }}
  .kpi-section span {{ color: {charts.INK_MUTED}; font-weight: 400; font-size: .8rem; }}
  .tat-grid {{ display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 12px; margin-bottom: 16px; }}
  .tat-grid.n1 {{ grid-template-columns: 1fr; }}
  .tat-grid.n2, .tat-grid.n4 {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
  @media (min-width: 1800px) {{ .tat-grid.n4 {{ grid-template-columns: repeat(4, minmax(0, 1fr)); }} }}
  @media (max-width: 1000px) {{ .tat-grid.n3 {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }} }}
  @media (max-width: 700px) {{ .tat-grid {{ grid-template-columns: 1fr !important; }} }}
  .tat-card {{ background: #FFFFFF; border: 1px solid rgba(11,37,69,.10); border-radius: 12px; padding: 14px 16px; }}
  .tat-card .head {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; }}
  .tat-card .title {{ color: {charts.NAVY}; font-weight: 650; font-size: .95rem; }}
  .tat-card .pill {{ background: #E3EEFB; color: #1C4F8F; font-size: .72rem; font-weight: 600; padding: 2px 9px;
                    border-radius: 999px; white-space: nowrap; }}
  .tat-card .total {{ margin-top: 6px; color: {charts.INK_2}; font-size: .82rem; }}
  .tat-card .total b {{ color: {charts.NAVY}; font-size: 1.7rem; font-weight: 650; margin-right: 4px; }}
  .tat-card .mini {{ display: flex; gap: 2px; height: 8px; border-radius: 4px; overflow: hidden; margin: 10px 0 12px;
                    background: #EEF2F7; }}
  .tat-card .mini span {{ display: block; height: 100%; }}
  .tat-card .stats {{ display: flex; flex-direction: column; gap: 6px; }}
  .tat-card .stat {{ background: #F5F7FB; border-radius: 8px; padding: 8px 12px; display: flex;
                    justify-content: space-between; align-items: center; gap: 10px; }}
  .tat-card .stat .k {{ color: {charts.INK}; font-size: .82rem; font-weight: 500; display: flex; gap: 8px; align-items: center; }}
  .tat-card .stat .k i {{ flex: none; width: 9px; height: 9px; border-radius: 2px; display: inline-block; }}
  .tat-card .stat .s {{ color: {charts.INK_MUTED}; font-size: .72rem; margin: 1px 0 0 17px; }}
  .tat-card .stat .v {{ color: {charts.NAVY}; font-size: 1.35rem; font-weight: 650; white-space: nowrap; }}
  .tat-card .stat .v .p, .kpi .value .p {{ color: {charts.INK_2}; font-size: .8rem; font-weight: 500; margin-left: 8px;
                                        background: #E9EEF6; border-radius: 999px; padding: 2px 8px; vertical-align: middle; }}
  .kpi .label i {{ display: inline-block; width: 9px; height: 9px; border-radius: 2px; margin-right: 6px; }}
  .tat-table-wrap {{ background: #FFFFFF; border: 1px solid rgba(11,37,69,.10); border-radius: 12px; overflow-x: auto;
                    margin-bottom: 18px; }}
  .tat-table {{ width: 100%; border-collapse: collapse; font-size: .86rem; color: {charts.INK}; }}
  .tat-table th {{ background: #F1F5FB; color: {charts.INK_2}; font-weight: 600; text-align: left; padding: 10px 12px;
                  white-space: nowrap; }}
  .tat-table th i {{ display: inline-block; width: 9px; height: 9px; border-radius: 2px; margin-right: 6px; }}
  .tat-table td {{ padding: 9px 12px; border-top: 1px solid #EEF2F7; white-space: nowrap; }}
  .tat-table .num {{ text-align: right; font-variant-numeric: tabular-nums; }}
  .tat-table td.num {{ font-weight: 650; color: {charts.NAVY}; }}
  .tat-table .pc {{ text-align: left; color: {charts.INK_2}; font-variant-numeric: tabular-nums; width: 1%; }}
  .tat-table .step {{ font-weight: 600; color: {charts.NAVY}; }}
  .tat-table .basis {{ color: {charts.INK_MUTED}; font-size: .78rem; }}
  .tat-table tr.total td {{ background: #F7F9FC; border-top: 2px solid #DDE5F0; }}
  .tat-card .foot {{ color: {charts.INK_MUTED}; font-size: .72rem; margin-top: 8px; }}
  @media (max-width: 640px) {{ .ts-meta {{ text-align: left; }}
                              .block-container {{ padding-top: 3.2rem; }} }}
  .card-title {{ color: {charts.NAVY}; font-weight: 650; font-size: 1rem; margin: 0; }}
  .card-note {{ color: {charts.INK_2}; font-size: .82rem; margin: 2px 0 4px; }}
  [class*="st-key-card"] {{ background: #FFFFFF; }}
  .chip {{ display: inline-block; padding: 4px 10px; margin: 0 6px 6px 0; border-radius: 999px; font-size: .8rem;
           background: #FFF1EA; color: #9A3A12; border: 1px solid #F7C7B1; }}
  .chip b {{ color: {charts.NAVY}; }}
  .section-note {{ color: {charts.INK_2}; font-size: .85rem; margin: 0 0 8px; }}
</style>
""")

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def secret(*path, default=None):
    """Read a value from st.secrets without failing when secrets.toml doesn't exist."""
    try:
        node = st.secrets
        for p in path:
            node = node[p]
        return node
    except Exception:
        return default


def password_gate() -> None:
    """Ask for APP_PASSWORD (if set in secrets) before showing anything."""
    expected = secret("APP_PASSWORD")
    if not expected or st.session_state.get("auth_ok"):
        return
    st.markdown(f"<div class='ts-header'><div><div class='ts-eyebrow'>TechnoSport · Brand Studio</div>"
                f"<h1>Shoot Dashboard</h1></div></div>", unsafe_allow_html=True)
    with st.form("login"):
        pw = st.text_input("Password", type="password")
        if st.form_submit_button("Open dashboard", type="primary"):
            if hmac.compare_digest(pw, str(expected)):
                st.session_state["auth_ok"] = True
                st.rerun()
            st.error("Wrong password.")
    st.stop()


@st.cache_data(ttl=600, show_spinner="Loading the tracker from Google Drive…")
def fetch_from_drive(file_id: str, access: str) -> tuple[bytes, dict, str]:
    if access == "public_link":
        data, meta = tk.download_public(file_id)
    else:
        data, meta = tk.download_with_service_account(file_id, dict(st.secrets["gcp_service_account"]))
    return data, meta, datetime.now(IST).strftime("%d %b %Y, %I:%M %p")


@st.cache_data(show_spinner="Reading the tracker…")
def parse_cached(data: bytes, tracker_name: str, today: str):
    return tk.parse_tracker(data, tk.TRACKERS[tracker_name], today=pd.Timestamp(today).date())


@st.cache_data(show_spinner=False)
def sheets_in(data: bytes) -> list[str]:
    return tk.list_sheets(data)


def load_workbook() -> tuple[bytes, str, str]:
    """Return (xlsx bytes, source label, loaded-at text)."""
    with st.sidebar.expander("Use a different file"):
        upload = st.file_uploader("Upload the tracker (.xlsx)", type=["xlsx"],
                                  help="Only for a quick test. The file stays in this browser session.")
    if upload is not None:
        return upload.getvalue(), f"Uploaded file · {upload.name}", datetime.now(IST).strftime("%d %b %Y, %I:%M %p")

    file_ref = secret("sheet", "file_id") or secret("sheet", "url")
    if file_ref:
        access = str(secret("sheet", "access", default="service_account"))
        if access != "public_link" and secret("gcp_service_account") is None:
            st.error("`[gcp_service_account]` is missing in secrets. Add the service account key, "
                     "or set `access = \"public_link\"` under `[sheet]`.")
            st.stop()
        try:
            data, meta, at = fetch_from_drive(tk.extract_file_id(str(file_ref)), access)
        except Exception as exc:  # show a readable message instead of a stack trace
            st.error(f"Could not load the tracker from Google Drive.\n\n{exc}")
            st.stop()
        label = f"Google Drive · {meta.get('name', 'tracker')}"
        if meta.get("modifiedTime"):
            changed = pd.Timestamp(meta["modifiedTime"]).tz_convert(IST).strftime("%d %b, %I:%M %p")
            label += f" · sheet edited {changed}"
        return data, label, at

    local = os.environ.get("TRACKER_FILE") or next(iter(sorted((APP_DIR / "data").glob("*.xlsx"))), None)
    if local and Path(local).exists():
        path = Path(local)
        return path.read_bytes(), f"Local file · {path.name}", datetime.now(IST).strftime("%d %b %Y, %I:%M %p")

    st.markdown("<div class='ts-header'><div><div class='ts-eyebrow'>TechnoSport · Brand Studio</div>"
                "<h1>Shoot Dashboard</h1></div></div>", unsafe_allow_html=True)
    st.info("No tracker connected yet. Upload the tracker in the sidebar (**Use a different file**), put the "
            ".xlsx in the `data/` folder, or connect the Google Sheet in `.streamlit/secrets.toml` (see README).")
    st.stop()


def fmt_days(v: float) -> str:
    return "–" if pd.isna(v) else f"{v:.1f} days"


def pct(part: int, whole: int) -> str:
    return f"{part / whole * 100:.0f}%" if whole else "–"


def card(key: str, title: str, note: str = ""):
    box = st.container(border=True, key=f"card_{key}")
    box.markdown(f"<p class='card-title'>{html.escape(title)}</p>"
                 + (f"<p class='card-note'>{html.escape(note)}</p>" if note else ""), unsafe_allow_html=True)
    return box


def show_chart(box, fig, key: str, table: pd.DataFrame | None = None) -> None:
    box.plotly_chart(fig, width="stretch", theme=None, config=charts.PLOTLY_CONFIG, key=f"fig_{key}")
    if table is not None and not table.empty:
        with box.expander("View as table"):
            st.dataframe(table, width="stretch", hide_index=False)


def stage_table(df: pd.DataFrame, dim: str, order: list | None = None) -> pd.DataFrame:
    t = pd.crosstab(df[dim], df["stage"]).reindex(columns=tk.STAGE_ORDER, fill_value=0)
    if order:
        t = t.reindex([o for o in order if o in t.index] + [i for i in t.index if i not in order])
    else:
        t = t.loc[t.sum(axis=1).sort_values(ascending=False).index]
    t.index.name = None
    return t


def multiselect_filter(container, label: str, series: pd.Series, key: str) -> list:
    options = sorted(series.dropna().unique().tolist(), key=lambda x: str(x))
    return container.multiselect(label, options, placeholder="All", key=key)


# ---------------------------------------------------------------------------
# TAT engine (same rules as the Apps Script email report)
# ---------------------------------------------------------------------------
# RULES (per step, per style / per SKU)
#  1. A style/SKU is judged from the Actual column of that step (Actual Shoot, Actual MT, ...).
#  2. Every SKU of the group has an Actual number -> COMPLETED.
#     The slowest SKU decides: Actual <= TAT = Completed within TAT, else Completed overdue.
#  3. No SKU of the group has an Actual number -> PENDING (BLANK_ACTUAL_* = "skip" leaves it out).
#     Pending within TAT / Pending overdue = days since the start date vs TAT.
#  4. Only some SKUs of a style are finished -> style is PENDING.
#     (PARTIAL_STYLE = "completed" judges it from the finished SKUs instead)
#  5. TAT cell blank -> not counted for that step.
#  6. "Shoot -> ..." steps: pending clock starts at the shoot date; not shot yet = not counted
#     (for a style, every SKU of the style must be shot).
#  7. DONE BY AGENCY (deliverable steps): Actual blank AND the step's Edit Date cell says
#     "Done By Agency" -> own bucket. Actual blank + Edit Date blank -> pending.
#     Actual blank but Edit Date is a real date -> completed, days = Edit Date - start date.
#     Style: all SKUs agency -> agency; agency + finished SKUs -> completed; any open SKU -> pending.
#
# Current setup:
#   Photo Shoot: Inward -> Shoot (SKU) · Inward -> Master Poster (style) · Inward -> PDF (style)
#                · Inward -> MT Catalog Image (SKU)
#   Video Shoot: Inward -> GT Videos (style) · Inward -> MT Videos (style)

BLANK_ACTUAL_STYLE = "pending"     # style with nothing finished:  "pending" | "skip"
BLANK_ACTUAL_SKU = "pending"       # SKU with nothing finished:    "pending" | "skip"
PARTIAL_STYLE = "pending"          # style with some SKUs finished: "pending" | "completed"
BLANK_TAT_USES_DEFAULT = False     # blank TAT cell: True = use the default TAT, False = not counted

# Header names are lower case; first match wins.
#   basis "Styles" | "SKUs" | "Both" (two cards: style-wise and SKU-wise)
#   start "inward" = days from the inward date | "shoot" = from the shoot date
TAT_SETUP = {
    "photo shoot": {
        "crew": ["photographer"], "shoot_outsourced": False,
        "shoot_tat": {"col": ["shoot tat"], "actual_col": ["actual shoot"], "tat": 2, "basis": "SKUs"},
        "steps": [
            {"key": "poster", "label": "Inward → Master Poster", "deliverable": ["master poster"],
             "tat_col": ["tat poster"], "actual_col": ["actual poster"], "tat": 7, "start": "shoot", "basis": "Styles"},
            {"key": "pdf", "label": "Inward → PDF", "deliverable": ["pdf"],
             "tat_col": ["tat pdf"], "actual_col": ["actual pdf"], "tat": 15, "start": "shoot", "basis": "Styles"},
            {"key": "mt", "label": "Inward → MT Catalog Image", "deliverable": ["mt catalog image"],
             "tat_col": ["tat mt"], "actual_col": ["actual mt"], "tat": 3, "start": "shoot", "basis": "SKUs"},
        ],
    },
    "video shoot": {
        "crew": ["videographer", "video grapher", "photographer"], "shoot_outsourced": True,
        # Edit Date: a date = done by the employee · blank = not done ·
        # no date but text like "Done", "Done By Agency" or "Pending on Boy" = done (counted in "Done by agency")
        "agency_words": ["agency", "pending on boy", "done"],
        # No separate "Done by agency · without date" group for Video Shoot
        "nodate_words": [],
        # Budget DPT leaves out a video the SKU doesn't need - but only while its Edit Date is blank.
        # If the Edit Date has a date, "Done By Agency" or "Pending on Boy", the work is still counted.
        "budget_keeps_done": True,
        "shoot_tat": None,
        "steps": [
            {"key": "gt", "label": "Inward → GT Videos", "deliverable": ["gt videos", "gt video"],
             "tat_col": ["tat gt video", "tat gt videos"], "actual_col": ["actual gt video", "actual gt videos"],
             "tat": 15, "start": "inward", "basis": "Styles", "days_from_dates": True},
            # The sheet's "Actual MT Video" column counts from the SHOOT date, not the inward date.
            # days_from_dates = True: days = Edit Date - Inward Date, worked out here; the sheet's
            # Actual column is only used when the Edit Date has no real date.
            {"key": "mt", "label": "Inward → MT Videos", "deliverable": ["mt videos", "mt video"],
             "tat_col": ["tat mt video", "tat mt videos"], "actual_col": ["actual mt video", "actual mt videos"],
             "tat": 3, "start": "inward", "basis": "SKUs", "days_from_dates": True},   # counted per SKU
        ],
    },
}

TAT_BUCKETS = [  # key, label, colour
    ("c_within", "Completed within TAT", charts.BLUE_DARK),
    ("c_over", "Completed overdue", charts.ORANGE_DARK),
    ("p_within", "Pending within TAT", charts.BLUE_MID),
    ("p_over", "Pending overdue", charts.ORANGE),
    ("agency", "Done by agency", getattr(charts, "AGENCY", "#6B4FA0")),
    ("nodate", "Done by agency · without date", getattr(charts, "GREY", "#B7B4AB")),   # Video Shoot only
]
_NUM_RE = re.compile(r"^\s*[-+]?(\d+\.?\d*|\.\d+)")
_MDY_RE = re.compile(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})")
_ISO_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})")


def _norm(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\s+", " ", str(v)).strip().lower()


def _blank(v) -> bool:
    return v is None or (isinstance(v, float) and pd.isna(v)) or (isinstance(v, str) and not v.strip()) \
        or v is pd.NaT


def _day(v):
    """Date cell -> day number (date.toordinal). Text dates are month/day/year. Time part ignored."""
    if _blank(v):
        return None
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.date().toordinal()
    if isinstance(v, date_cls):
        return v.toordinal()
    s = str(v).strip()
    m = _MDY_RE.match(s)
    if m:
        mo, d, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        if mo > 12 and d <= 12:  # can't be month/day/year, so swap rather than lose the row
            mo, d = d, mo
        try:
            return date_cls(y, mo, d).toordinal()
        except ValueError:
            return None
    m = _ISO_RE.match(s)
    if m:
        try:
            return date_cls(int(m.group(1)), int(m.group(2)), int(m.group(3))).toordinal()
        except ValueError:
            return None
    return None


def _num(v):
    """Number from a cell, or None when blank / not a number."""
    if _blank(v) or isinstance(v, (bool, datetime, date_cls, pd.Timestamp)):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = _NUM_RE.match(str(v))
    return float(m.group(0)) if m else None


def _is_agency(v, words=("agency",)) -> bool:
    return isinstance(v, str) and any(w in re.sub(r"\s+", " ", v).lower() for w in words)


@st.cache_data(show_spinner=False)
def tat_read_rows(data: bytes, sheet: str, kind: str) -> list[dict]:
    """Read one tracker sheet straight from the workbook (one dict per SKU row)."""
    setup = TAT_SETUP[kind]
    raw = pd.read_excel(io.BytesIO(data), sheet_name=sheet, header=None, dtype=object)
    values = raw.where(pd.notna(raw), None).values.tolist()

    hr = next((i for i, row in enumerate(values[:15])
               if "sku" in [_norm(x) for x in row] and "inward date" in [_norm(x) for x in row]), -1)
    if hr < 0:
        raise ValueError(f'Header row (SKU / inward date) not found in "{sheet}".')
    H = [_norm(x) for x in values[hr]]

    def find_any(names):
        return next((H.index(n) for n in names if n in H), -1)

    def need(names):
        ix = find_any(names)
        if ix < 0:
            raise ValueError(f'Column "{names[0]}" not found in "{sheet}".')
        return ix

    def edit_date_before(c):  # "Edit Date | Editor Name | Deliverable"
        return next((j for j in range(c - 1, max(-1, c - 5), -1) if H[j].startswith("edit date")), -1)

    c_inward, c_sku = need(["inward date", "inward"]), need(["sku"])
    c_style, c_shoot = find_any(["style code", "style"]), need(["shoot date"])
    c_crew = find_any(setup["crew"])
    c_budget = find_any(["budget dpt", "budget"])
    sh = setup["shoot_tat"]
    c_shoot_tat = find_any(sh["col"]) if sh else -1
    c_shoot_act = find_any(sh["actual_col"]) if sh else -1
    step_cols = []
    for stp in setup["steps"]:
        c = need(stp["deliverable"])
        step_cols.append((stp["key"], edit_date_before(c), find_any(stp["tat_col"]),
                          find_any(stp["actual_col"]), stp["tat"], c))

    def tat_of(row, col, dflt):
        if col < 0:
            return dflt
        n_ = _num(row[col])
        return n_ if n_ is not None else (dflt if BLANK_TAT_USES_DEFAULT else None)

    out = []
    for r in range(hr + 1, len(values)):
        row = values[r]
        sku = "" if _blank(row[c_sku]) else str(row[c_sku]).strip()
        inward = _day(row[c_inward])
        if not sku or inward is None:
            continue
        shoot_cell = row[c_shoot]
        crew_cell = row[c_crew] if c_crew > -1 else ""
        style = (str(row[c_style]).strip() if c_style > -1 and not _blank(row[c_style]) else "") or sku
        o = {
            "sheet_row": r + 1, "sku": sku, "style": style, "inward": inward, "shoot": _day(shoot_cell),
            "has_shoot_actual": c_shoot_act > -1,
            "shoot_actual": _num(row[c_shoot_act]) if c_shoot_act > -1 else None,
            "shoot_outsourced": setup["shoot_outsourced"] and (
                "outsourc" in str(shoot_cell or "").lower() or "outsourc" in str(crew_cell or "").lower()),
            "steps": {}, "tat": {},
            "budget_text": re.sub(r"\s+", " ", str(row[c_budget])).strip()
                           if c_budget > -1 and not _blank(row[c_budget]) else "",
            "budget": set(re.findall(r"[A-Z]+", str(row[c_budget] or "").upper())) & {"GT", "MT"}
                      if c_budget > -1 and not _blank(row[c_budget]) else set(),
        }
        if sh:
            o["tat"]["shoot"] = tat_of(row, c_shoot_tat, sh["tat"])
        for key, d_col, t_col, a_col, dflt, s_col in step_cols:
            edit_cell = row[d_col] if d_col > -1 else None
            # "Done By Agency" can be typed in the Edit Date, the Editor Name or the status column
            # (e.g. Edit Date blank, Editor Name + GT Videos = "Done By Agency") - any of them counts
            cells = [edit_cell] + ([row[d_col + 1]] if d_col > -1 and d_col + 1 < s_col else []) + [row[s_col]]
            words = setup.get("agency_words", ("agency",))
            agency = _is_agency(edit_cell, words) or (
                _day(edit_cell) is None and any(_is_agency(x, words) for x in cells[1:]))
            nodate = bool(setup.get("nodate_words")) and agency and _day(edit_cell) is None and any(
                _is_agency(x, setup["nodate_words"]) for x in cells)
            o["steps"][key] = {"date": None if agency else _day(edit_cell), "agency": agency and not nodate,
                               "nodate": nodate,
                               "actual": _num(row[a_col]) if a_col > -1 else None}
            o["tat"][key] = tat_of(row, t_col, dflt)
        out.append(o)
    return out


def tat_stages(setup: dict) -> list[dict]:
    stages = []
    if setup["shoot_tat"]:
        stages.append({"key": "shoot", "label": "Inward → Shoot", "tat": setup["shoot_tat"]["tat"],
                       "start": "inward", "basis": setup["shoot_tat"].get("basis", "Styles")})
    out = []
    for s_ in stages + setup["steps"]:
        if s_["basis"] == "Both":
            out += [{**s_, "basis": "Styles", "label": s_["label"] + " (style-wise)"},
                    {**s_, "basis": "SKUs", "label": s_["label"] + " (SKU-wise)"}]
        else:
            out.append(s_)
    return out


def _stage_input(r: dict, stg: dict, today_n: int) -> dict:
    """What one SKU contributes to a step: its Actual days, start date, TAT and agency flag."""
    if stg["key"] == "shoot":
        if r["has_shoot_actual"]:
            a = r["shoot_actual"]
        else:
            a = max(0, r["shoot"] - r["inward"]) if (r["shot"] and r["shoot"] is not None) else None
        return {"actual": a, "start": r["inward"], "tat": r["tat"].get("shoot"), "agency": False, "nodate": False}
    s_ = r["steps"][stg["key"]]
    start_ = r["inward"]
    if stg["start"] == "shoot":
        start_ = r["shoot"] if (r["shoot"] is not None and r["shoot"] <= today_n) else None
    act = s_["actual"]
    if s_["date"] is not None and start_ is not None and (act is None or stg.get("days_from_dates")):
        act = max(0, s_["date"] - start_)   # Edit Date - start date (inward or shoot, per the step)
    return {"actual": act, "start": start_, "tat": r["tat"].get(stg["key"]),
            "agency": act is None and s_["agency"], "nodate": act is None and s_.get("nodate", False)}


def _group_bucket(g: list[dict], stg: dict, today_n: int):
    """One style (or one SKU) -> 'c_within' | 'c_over' | 'p_within' | 'p_over' | 'agency' | None."""
    tats = [x["tat"] for x in g if x["tat"] is not None]
    if not tats:
        return None                                                    # rule 5
    tat = tats[0]
    filled = [x["actual"] for x in g if x["actual"] is not None]
    agency_n = sum(1 for x in g if x["actual"] is None and x["agency"])
    nodate_n = sum(1 for x in g if x["actual"] is None and x.get("nodate"))
    open_n = len(g) - len(filled) - agency_n - nodate_n
    handed = "agency" if agency_n else "nodate"                        # finished without our own date
    starts = [x["start"] for x in g if x["start"] is not None]

    def completed():
        return "c_within" if max(filled) <= tat else "c_over"

    def pending():
        if stg["start"] == "shoot":
            if len(starts) < len(g):
                return None                                            # not shot yet (rule 6)
            s0 = max(starts)
        else:
            s0 = min(starts) if starts else None
        if s0 is None:
            return None
        return "p_within" if (today_n - s0) <= tat else "p_over"

    if open_n == 0:
        return completed() if filled else handed                       # rules 2 and 7
    if not filled and agency_n == 0 and nodate_n == 0:                 # rule 3
        mode = BLANK_ACTUAL_SKU if stg["basis"] == "SKUs" else BLANK_ACTUAL_STYLE
        return pending() if mode == "pending" else None
    if PARTIAL_STYLE == "completed":
        return completed() if filled else handed
    return pending()                                                   # rule 4


def _needs_step(r: dict, stg: dict, setup: dict) -> bool:
    """Budget DPT: GT / MT / GT + MT decides which steps a SKU is counted in (blank = all steps)."""
    kind = next((k for k, v in TAT_SETUP.items() if v is setup), None)
    token = STEP_NEEDS.get(kind, {}).get(stg["key"])
    if token is None or not r.get("budget"):
        return True
    if token in r["budget"]:
        return True
    if setup.get("budget_keeps_done"):
        st_ = r.get("steps", {}).get(stg["key"], {})
        return bool(st_.get("date") is not None or st_.get("agency") or st_.get("nodate"))
    return False


def tat_report(rows: list[dict], setup: dict, today_n: int) -> list[dict]:
    rows = [dict(r) for r in rows if r["inward"] <= today_n]
    for r in rows:
        r["shot"] = r["shoot_outsourced"] or (r["shoot"] is not None and r["shoot"] <= today_n)
    by_style: dict[str, list] = {}
    for r in rows:
        by_style.setdefault(r["style"], []).append(r)
    result = []
    for stg in tat_stages(setup):
        stat = {"key": stg["key"], "label": stg["label"], "tat": stg["tat"], "basis": stg["basis"],
                "not_counted": 0, "tats": set(), **{k: 0 for k, _, _ in TAT_BUCKETS},
                "has_nodate": bool(setup.get("nodate_words"))}
        groups = [[r] for r in rows] if stg["basis"] == "SKUs" else list(by_style.values())
        # leave out SKUs whose Budget DPT doesn't need this step (e.g. MT image for a GT-only SKU)
        groups = [[r for r in g if _needs_step(r, stg, setup)] for g in groups]
        groups = [g for g in groups if g]
        for g in groups:
            inputs = [_stage_input(r, stg, today_n) for r in g]
            b = _group_bucket(inputs, stg, today_n)
            if b is None:
                stat["not_counted"] += 1
            else:
                stat[b] += 1
                stat["tats"].update(x["tat"] for x in inputs if x["tat"] is not None)
        stat["counted"] = sum(stat[k] for k, _, _ in TAT_BUCKETS)
        result.append(stat)
    return result


def _tat_text(stat: dict) -> str:
    t = sorted(stat["tats"]) or [stat["tat"]]
    return f"{t[0]:g}" if t[0] == t[-1] else f"{t[0]:g}–{t[-1]:g}"


def _buckets_for(stat: dict) -> list:
    """Inward -> Shoot has no edit date, so it has no 'Done by agency' bucket."""
    return [b for b in TAT_BUCKETS
            if not (b[0] in ("agency", "nodate") and stat["key"] == "shoot")
            and not (b[0] == "nodate" and not stat.get("has_nodate"))]


def tat_report_card(stat: dict) -> str:
    unit = "SKU" if stat["basis"] == "SKUs" else "style"
    total = stat["counted"]
    buckets = _buckets_for(stat)
    bar = "".join(f"<span style='width:{stat[k] / total * 100:.2f}%;background:{c}'></span>"
                  for k, _, c in buckets if stat[k] and total)
    stat_html = "".join(
        f"<div class='stat'><div class='k'><i style='background:{c}'></i>{html.escape(lbl)}</div>"
        f"<div class='v'>{stat[k]:,}<span class='p'>{pct(stat[k], total)}</span></div></div>"
        for k, lbl, c in buckets)
    nc = stat["not_counted"]
    return (
        f"<div class='tat-card'><div class='head'><span class='title'>{html.escape(stat['label'])}</span>"
        f"<span class='pill'>TAT {_tat_text(stat)} days</span></div>"
        f"<div class='total'><b>{total:,}</b>{unit}{'s' if total != 1 else ''} counted · per {unit}</div>"
        f"<div class='mini'>{bar}</div><div class='stats'>{stat_html}</div>"
        f"<div class='foot'>{nc:,} {unit}{'s' if nc != 1 else ''} not counted</div></div>"
    )


def tat_report_table(stats: list[dict]) -> str:
    dot = lambda c: f"<i style='background:{c}'></i>"
    buckets_all = [b for b in TAT_BUCKETS if b[0] != "nodate" or any(x.get("has_nodate") for x in stats)]
    head = ("<tr><th>Step</th><th>TAT</th><th>Counted in</th><th class='num'>Counted</th>"
            + "".join(f"<th class='num' colspan='2'>{dot(c)}{html.escape(lbl)}</th>" for _, lbl, c in buckets_all)
            + "<th class='num'>Not counted</th></tr>")
    body = ""
    for i, s_ in enumerate(stats, start=1):
        keys = {k for k, _, _ in _buckets_for(s_)}
        cells = "".join(
            (f"<td class='num'>{s_[k]:,}</td><td class='pc'>{pct(s_[k], s_['counted'])}</td>" if k in keys
             else "<td class='num'>–</td><td class='pc'></td>") for k, _, _ in buckets_all)
        body += (f"<tr><td class='step'>{i}. {html.escape(s_['label'])}</td><td>{_tat_text(s_)} days</td>"
                 f"<td class='basis'>{s_['basis']}</td><td class='num'>{s_['counted']:,}</td>{cells}"
                 f"<td class='num'>{s_['not_counted']:,}</td></tr>")
    return (f"<div class='tat-table-wrap'><table class='tat-table'><thead>{head}</thead>"
            f"<tbody>{body}</tbody></table></div>")


def stage_completion_report(stats: list[dict]) -> str:
    """Stage-wise completion from the TAT engine: same steps and same per-SKU / per-style counting
    as the TAT cards. Completed = within TAT + overdue, Pending = within TAT + overdue."""
    dot = lambda c: f"<i style='background:{c}'></i>"
    agency_c = getattr(charts, "AGENCY", "#6B4FA0")
    head = ("<tr><th>Stage</th><th>Counted in</th><th class='num'>Total</th>"
            f"<th class='num' colspan='2'>{dot(charts.BLUE_DARK)}Completed</th>"
            f"<th class='num' colspan='2'>{dot(agency_c)}Done by agency</th>"
            + (f"<th class='num' colspan='2'>{dot(getattr(charts, 'GREY', '#B7B4AB'))}Done by agency · without date</th>"
               if any(x.get("has_nodate") for x in stats) else "") +
            f"<th class='num' colspan='2'>{dot(charts.ORANGE)}Pending</th>"
            "<th class='num'>Not counted</th></tr>")
    body = ""
    for i, s_ in enumerate(stats, start=1):
        total = s_["counted"]
        done = s_["c_within"] + s_["c_over"]
        pend = s_["p_within"] + s_["p_over"]
        ag = (f"<td class='num'>{s_['agency']:,}</td><td class='pc'>{pct(s_['agency'], total)}</td>"
              if s_["key"] != "shoot" else "<td class='num'>–</td><td class='pc'></td>")
        if any(x.get("has_nodate") for x in stats):
            ag += (f"<td class='num'>{s_['nodate']:,}</td><td class='pc'>{pct(s_['nodate'], total)}</td>"
                   if s_["key"] != "shoot" else "<td class='num'>–</td><td class='pc'></td>")
        body += (f"<tr><td class='step'>{i}. {html.escape(s_['label'])}</td><td class='basis'>{s_['basis']}</td>"
                 f"<td class='num'>{total:,}</td>"
                 f"<td class='num'>{done:,}</td><td class='pc'>{pct(done, total)}</td>{ag}"
                 f"<td class='num'>{pend:,}</td><td class='pc'>{pct(pend, total)}</td>"
                 f"<td class='num'>{s_['not_counted']:,}</td></tr>")
    return (f"<div class='tat-table-wrap'><table class='tat-table'><thead>{head}</thead>"
            f"<tbody>{body}</tbody></table></div>")


def tat_detail(rows: list[dict], setup: dict, today_n: int, stg: dict) -> pd.DataFrame:
    """One line per style (or SKU) for one step, with the same bucket the TAT cards use."""
    rows = [dict(r) for r in rows if r["inward"] <= today_n]
    for r in rows:
        r["shot"] = r["shoot_outsourced"] or (r["shoot"] is not None and r["shoot"] <= today_n)
    if stg["basis"] == "SKUs":
        groups = [[r] for r in rows]
    else:
        by_style: dict[str, list] = {}
        for r in rows:
            by_style.setdefault(r["style"], []).append(r)
        groups = list(by_style.values())
    groups = [[r for r in g if _needs_step(r, stg, setup)] for g in groups]
    groups = [g for g in groups if g]

    def as_date(n):
        return date_cls.fromordinal(int(n)) if n is not None else None

    out = []
    for g in groups:
        inputs = [_stage_input(r, stg, today_n) for r in g]
        b = _group_bucket(inputs, stg, today_n)
        if b is None:
            continue
        tat = next(x["tat"] for x in inputs if x["tat"] is not None)
        filled = [x["actual"] for x in inputs if x["actual"] is not None]
        starts = [x["start"] for x in inputs if x["start"] is not None]
        if stg["key"] == "shoot":
            done_on = [r["shoot"] for r in g if r["shoot"] is not None]
        else:
            done_on = [r["steps"][stg["key"]]["date"] for r in g if r["steps"][stg["key"]]["date"] is not None]
        days_taken = max(filled) if filled and b.startswith("c_") else None
        s0 = (max(starts) if stg["start"] == "shoot" else min(starts)) if starts else None
        days_open = (today_n - s0) if (s0 is not None and b.startswith("p_")) else None
        over = (days_taken - tat if b == "c_over" else days_open - tat if b == "p_over" else None)
        out.append({
            "_bucket": b,
            "Style code": g[0]["style"],
            **({} if stg["basis"] == "Styles" else {"SKU": g[0]["sku"]}),
            "Budget DPT": " / ".join(dict.fromkeys(r.get("budget_text") or "Not set" for r in g)),
            "SKUs": len(g),
            "SKU list": ", ".join(r["sku"] for r in g),
            "Rows in sheet": ", ".join(str(r["sheet_row"]) for r in g),
            "Inward date": as_date(min(r["inward"] for r in g)),
            "Shoot date": as_date(max(r["shoot"] for r in g if r["shoot"] is not None))
                          if any(r["shoot"] is not None for r in g) else None,
            "Done on": as_date(max(done_on)) if done_on and b.startswith("c_") else None,
            "TAT (days)": tat,
            "Days taken": days_taken,
            "Days pending": days_open,
            "Days over TAT": over,
        })
    df_ = pd.DataFrame(out)
    if not df_.empty:
        df_ = df_.sort_values(["Days over TAT", "Inward date"], ascending=[False, True], na_position="last")
    return df_


# ---------------------------------------------------------------------------
# App
# ---------------------------------------------------------------------------
password_gate()

st.sidebar.markdown("### 📸 Brand Studio")
data, source_label, loaded_at = load_workbook()

available = [name for name, cfg in tk.TRACKERS.items() if cfg.sheet in sheets_in(data)]
if not available:
    st.error(f"None of these sheets were found in the file: {', '.join(c.sheet for c in tk.TRACKERS.values())}.")
    st.stop()
tracker_name = st.sidebar.radio("Tracker", available, index=0)
cfg = tk.TRACKERS[tracker_name]

outsourced_ok = st.sidebar.toggle(
    "Count outsourced as complete", value=True,
    help="On: a deliverable marked 'Outsource' counts as handled. Off: only 'Done' counts as complete.")

if st.sidebar.button("Refresh data", icon=":material/refresh:", width="stretch"):
    st.cache_data.clear()
    st.rerun()
st.sidebar.caption(f"**Source:** {source_label}  \n**Loaded:** {loaded_at}  \nGoogle Drive data refreshes every 10 minutes.")

today = datetime.now(IST).date()
try:
    base_df, issues = parse_cached(data, tracker_name, today.isoformat())
except Exception as exc:
    st.error(f"Could not read the '{cfg.sheet}' sheet: {exc}")
    st.stop()
if base_df.empty:
    st.warning(f"The '{cfg.sheet}' sheet has no SKU rows yet.")
    st.stop()
df_all = tk.add_stage(base_df, cfg, outsourced_ok)

# Header
st.markdown(
    f"<div class='ts-header'><div><div class='ts-eyebrow'>TechnoSport · Brand Studio</div>"
    f"<h1>{html.escape(cfg.name)} Dashboard</h1></div>"
    f"<div class='ts-meta'>{html.escape(source_label)}<br>Loaded {html.escape(loaded_at)}</div></div>",
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Filters (one row, above everything they affect)
# ---------------------------------------------------------------------------
with st.container(border=True, key="card_filters"):
    c1, c5, c2, c3, c4 = st.columns([1.3, 1, 1, 1, 1])
    dmin, dmax = df_all["inward_date"].min(), df_all["inward_date"].max()
    has_dates = pd.notna(dmin) and pd.notna(dmax)
    if has_dates:
        dr = c1.date_input("Inward date", value=(dmin.date(), dmax.date()), min_value=dmin.date(),
                           max_value=dmax.date(), format="DD/MM/YYYY", key=f"{tracker_name}_dates")
    f_style = multiselect_filter(c5, "Style code", df_all["style"], f"{tracker_name}_style")
    f_project = multiselect_filter(c2, "Project (shoot type)", df_all["project"], f"{tracker_name}_project")
    f_cat = multiselect_filter(c3, "Super category", df_all["super_category"], f"{tracker_name}_cat")
    f_budget = multiselect_filter(c4, "Budget DPT", df_all["budget"], f"{tracker_name}_budget")
    with st.expander("More filters"):
        m1, m2, m3, m4, m5 = st.columns(5)
        f_vertical = multiselect_filter(m1, "Vertical", df_all["vertical"], f"{tracker_name}_vertical")
        f_ideal = multiselect_filter(m2, "Ideal for", df_all["ideal_for"], f"{tracker_name}_ideal")
        models = pd.Series(sorted({p for v in df_all["model"] for p in tk.split_people(v)}))
        f_model = multiselect_filter(m3, "Model", models, f"{tracker_name}_model")
        stylists = pd.Series(sorted({p for v in df_all["stylist"] for p in tk.split_people(v)}))
        f_stylist = multiselect_filter(m4, "Stylist", stylists, f"{tracker_name}_stylist")
        f_search = m5.text_input("Search SKU / style / colour", key=f"{tracker_name}_search").strip().lower()

mask = pd.Series(True, index=df_all.index)
if has_dates and isinstance(dr, (tuple, list)) and len(dr) == 2:
    start, end = pd.Timestamp(dr[0]), pd.Timestamp(dr[1])
    in_range = df_all["inward_date"].between(start, end)
    full_range = start <= dmin and end >= dmax
    mask &= in_range | (df_all["inward_date"].isna() & full_range)
for values, column in [(f_style, "style"), (f_project, "project"), (f_cat, "super_category"), (f_budget, "budget"),
                       (f_vertical, "vertical"), (f_ideal, "ideal_for")]:
    if values:
        mask &= df_all[column].isin(values)
if f_model:
    mask &= df_all["model"].map(lambda v: bool(set(tk.split_people(v)) & set(f_model)))
if f_stylist:
    mask &= df_all["stylist"].map(lambda v: bool(set(tk.split_people(v)) & set(f_stylist)))
if f_search:
    hay = (df_all["sku"].fillna("") + " " + df_all["style"].fillna("") + " " + df_all["colour"].fillna("")).str.lower()
    mask &= hay.str.contains(f_search, regex=False)
df = df_all[mask]

if df.empty:
    st.info("No SKUs match the filters. Clear a filter to see data.")
    st.stop()

# Style-level frame (one row per style) for the style-based TAT cards, step table
# and TAT charts. the top KPI tiles,
# Pending, Team and All data tabs stay on the SKU frame `df`.
if cfg.tat:
    df_style = tk.style_tat_frame(df, cfg, today)
else:
    df_style = df.copy()

# ---------------------------------------------------------------------------
# KPIs
# ---------------------------------------------------------------------------
n = len(df)
n_complete = int((df["stage"] == "Complete").sum())
n_shot = int(df["shoot_status"].isin(tk.SHOT_STATUSES).sum())
n_wait_shoot = int((df["stage"] == "Pending shoot").sum())
n_editing = int((df["stage"] == "In editing").sum())
oldest_wait = df.loc[df["stage"] == "Pending shoot", "days_since_inward"].max()
tat_rules = {r.deliverable: r for r in cfg.tat}


def tile(label: str, value: str, note: str, tag: str = "", dot: str = "") -> str:
    dot_html = f"<i style='background:{dot}'></i>" if dot else ""
    return (f"<div class='kpi'><div class='label'>{dot_html}{html.escape(label)}</div><div class='value'>{value}</div>"
            f"<div class='note'>{html.escape(note)}</div>{tag}</div>")


status_tiles = [
    tile("SKUs inwarded", f"{n:,}", f"{df['style'].nunique():,} style{'s' if df['style'].nunique() != 1 else ''}"),
    tile("Shot", f"{n_shot:,}", f"{pct(n_shot, n)} of inward"),
    tile("Waiting for shoot", f"{n_wait_shoot:,}",
         f"oldest waiting {int(oldest_wait)} days" if n_wait_shoot and pd.notna(oldest_wait) else "none waiting"),
    tile("In editing", f"{n_editing:,}", "shot, deliverables not all done"),
]

n_styles = df["style"].nunique()
n_sku = len(df)


def step_name(d: str) -> str:
    """'Inward → Shoot', 'Shoot → MT Catalog Image', ..."""
    rule = tat_rules.get(d)
    start_word = "Shoot" if rule is not None and rule.start == "shoot" else "Inward"
    return f"{start_word} → {cfg.label(d)}"


def tat_target_text(target: pd.Series) -> str:
    return f"{target.min():g}" if target.min() == target.max() else f"{target.min():g}–{target.max():g}"


def stage_completion_table(frame: pd.DataFrame) -> str:
    """HTML table: per stage, how many STYLES are completed vs pending.

    A style is completed at a stage only when every SKU in it has finished that stage.
    Pending = not completed yet (this includes styles that are already overdue).
    """
    ok = {"Done", "Not needed"} | ({"Outsourced"} if outsourced_ok else set())
    key = frame["style"].fillna("Not set")
    steps = [("Inward → Shoot", frame["shoot_status"].isin(tk.SHOT_STATUSES))]
    for d in cfg.deliverables:
        steps.append((step_name(d), frame[f"{d}__status"].isin(ok)))

    body = ""
    for name, flag in steps:
        done = flag.groupby(key).all()
        total, completed = len(done), int(done.sum())
        pending = total - completed
        body += (f"<tr><td class='step'>{html.escape(name)}</td><td class='num'>{total:,}</td>"
                 f"<td class='num'>{completed:,}</td><td class='pc'>{pct(completed, total)}</td>"
                 f"<td class='num'>{pending:,}</td><td class='pc'>{pct(pending, total)}</td></tr>")
    dot = lambda c: f"<i style='background:{c}'></i>"
    head = ("<tr><th>Stage</th><th class='num'>Total styles</th>"
            f"<th class='num' colspan='2'>{dot(charts.BLUE_DARK)}Completed</th>"
            f"<th class='num' colspan='2'>{dot(charts.ORANGE)}Pending</th></tr>")
    return (f"<div class='tat-table-wrap'><table class='tat-table'><thead>{head}</thead>"
            f"<tbody>{body}</tbody></table></div>")


# TAT cards and summary: read straight from the sheet with the Apps Script rules (see the TAT engine).
tat_kind = next((k for k in TAT_SETUP if k in str(cfg.sheet).lower() or k in str(tracker_name).lower()), None)
tat_stats, tat_error, picked = [], "", []
if tat_kind:
    try:
        tat_rows = tat_read_rows(data, cfg.sheet, tat_kind)
        # use only the SKUs left after the filters (matched on sheet row + SKU, or on SKU)
        keep = dict(zip(df["sheet_row"].astype(int), df["sku"].astype(str).str.strip().str.lower()))
        picked = [r for r in tat_rows if keep.get(r["sheet_row"]) == r["sku"].lower()]
        if len(picked) < 0.5 * min(len(df), len(tat_rows)):
            skus = set(keep.values())
            picked = [r for r in tat_rows if r["sku"].lower() in skus]
        tat_stats = tat_report(picked, TAT_SETUP[tat_kind], today.toordinal())
    except Exception as exc:
        tat_error = f"Could not build the TAT cards: {exc}"
tat_cards = [tat_report_card(s_) for s_ in tat_stats]
RULE_NOTE = {
    "photo shoot": "Budget DPT: GT = Master Poster + PDF, MT = MT Catalog Image, GT + MT = all three",
    "video shoot": "Budget DPT: GT = GT Videos, MT = MT Videos, GT + MT = both · Edit Date: date = done by "
                   "employee, blank = not done, no date but Done / Done By Agency / Pending on Boy = done "
                   "(counted in Done by agency)",
}
sku_steps = [s_["label"] for s_ in tat_stats if s_["basis"] == "SKUs"]
sku_note = (" and ".join(sku_steps) + " counted in SKUs, other steps in styles") if sku_steps \
    else "counted in styles"

kpi_html = (
    f"<div class='kpi-grid' style='grid-template-columns: repeat({len(status_tiles)}, minmax(0, 1fr))'>"
    + "".join(status_tiles) + "</div>"
    + (f"<div class='kpi-section'>Turnaround vs TAT <span>· {html.escape(sku_note)} · from the Actual columns "
       "· calendar days · " + html.escape(RULE_NOTE.get(tat_kind, "")) + "</span></div>"
       + f"<div class='tat-grid n{min(len(tat_cards), 4)}'>" + "".join(tat_cards) + "</div>"
       + "<div class='kpi-section'>TAT summary by step <span>· % = share of the step's counted total "
         "· not counted = not shot yet or no TAT</span></div>"
       + tat_report_table(tat_stats) if tat_stats else "")
    + ("<div class='kpi-section'>Stage-wise completion <span>· same steps and counting as the cards · "
       "completed = within TAT + overdue · pending = within TAT + overdue · a style is completed only when "
       "every SKU has finished</span></div>" + stage_completion_report(tat_stats)
       if tat_stats else
       "<div class='kpi-section'>Stage-wise completion <span>· styles · completed = every SKU in the style has "
       "finished the stage · pending includes overdue</span></div>" + stage_completion_table(df))
)
if tat_error:
    st.warning(tat_error)
st.markdown(kpi_html, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# TAT details: pick a step, then a status, to see the styles / SKUs in it
# ---------------------------------------------------------------------------
if tat_stats:
    with st.container(border=True, key="card_tat_detail"):
        st.markdown("<p class='card-title'>TAT details</p>"
                    "<p class='card-note'>Pick a step, then a status, to see the styles or SKUs in it. "
                    "Same rules and counts as the cards above. Row numbers match the Google Sheet.</p>",
                    unsafe_allow_html=True)
        steps = {s_["label"]: s_ for s_ in tat_stats}
        step_label = st.segmented_control("Charts show TAT for", list(steps), default=list(steps)[0],
                                          required=True, key=f"{tracker_name}_tat_step")
        stat = steps.get(step_label) or tat_stats[0]
        stg = next(x for x in tat_stages(TAT_SETUP[tat_kind]) if x["label"] == stat["label"])
        buckets = _buckets_for(stat)
        options = {f"{lbl} ({stat[k]:,})": k for k, lbl, _ in buckets}
        pick = st.segmented_control("Status", list(options), default=list(options)[0], required=True,
                                    key=f"{tracker_name}_tat_bucket_{stat['key']}_{stat['basis']}")
        bucket_key = options.get(pick, buckets[0][0])
        bucket_label = next(lbl for k, lbl, _ in buckets if k == bucket_key)

        detail = tat_detail(picked, TAT_SETUP[tat_kind], today.toordinal(), stg)
        shown = detail[detail["_bucket"] == bucket_key].drop(columns="_bucket") if not detail.empty else detail
        unit = "SKU" if stat["basis"] == "SKUs" else "style"
        st.markdown(f"<p class='section-note'><b>{len(shown):,}</b> {unit}{'s' if len(shown) != 1 else ''} · "
                    f"{html.escape(stat['label'])} · {html.escape(bucket_label)}</p>", unsafe_allow_html=True)
        if shown.empty:
            st.info("Nothing in this status.")
        else:
            # keep only the columns that mean something for this status
            if bucket_key.startswith("c_"):
                shown = shown.drop(columns=["Days pending"])
            elif bucket_key.startswith("p_"):
                shown = shown.drop(columns=["Done on", "Days taken"])
            else:  # agency
                shown = shown.drop(columns=["Done on", "Days taken", "Days pending", "Days over TAT"])
            if bucket_key in ("c_within", "p_within") and "Days over TAT" in shown:
                shown = shown.drop(columns=["Days over TAT"])
            if stat["basis"] == "SKUs":
                shown = shown.drop(columns=["SKUs", "SKU list"])
            st.dataframe(shown, width="stretch", hide_index=True, height=min(38 + 35 * len(shown), 560),
                         column_config={
                             "Inward date": st.column_config.DateColumn(format="DD-MM-YYYY"),
                             "Shoot date": st.column_config.DateColumn(format="DD-MM-YYYY"),
                             "Done on": st.column_config.DateColumn(format="DD-MM-YYYY"),
                             "TAT (days)": st.column_config.NumberColumn(format="%g"),
                             "Days taken": st.column_config.NumberColumn(format="%g"),
                             "Days pending": st.column_config.NumberColumn(format="%g"),
                             "Days over TAT": st.column_config.NumberColumn(format="%g"),
                             "SKU list": st.column_config.TextColumn(width="large"),
                         })
            st.download_button(
                "Download list (CSV)", shown.to_csv(index=False).encode("utf-8-sig"),
                file_name=f"{cfg.name.lower().replace(' ', '_')}_{stat['key']}_{bucket_key}_{today:%Y%m%d}.csv",
                mime="text/csv", icon=":material/download:")
