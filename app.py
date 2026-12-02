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
        "shoot_tat": None,
        "steps": [
            {"key": "gt", "label": "Inward → GT Videos", "deliverable": ["gt videos", "gt video"],
             "tat_col": ["tat gt video", "tat gt videos"], "actual_col": ["actual gt video", "actual gt videos"],
             "tat": 15, "start": "inward", "basis": "Styles"},
            {"key": "mt", "label": "Inward → MT Videos", "deliverable": ["mt videos", "mt video"],
             "tat_col": ["tat mt video", "tat mt videos"], "actual_col": ["actual mt video", "actual mt videos"],
             "tat": 3, "start": "inward", "basis": "Styles"},
        ],
    },
}

TAT_BUCKETS = [  # key, label, colour
    ("c_within", "Completed within TAT", charts.BLUE_DARK),
    ("c_over", "Completed overdue", charts.ORANGE_DARK),
    ("p_within", "Pending within TAT", charts.BLUE_MID),
    ("p_over", "Pending overdue", charts.ORANGE),
    ("agency", "Done by agency", getattr(charts, "AGENCY", "#6B4FA0")),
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


def _is_agency(v) -> bool:
    return isinstance(v, str) and "agency" in v.lower()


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
    sh = setup["shoot_tat"]
    c_shoot_tat = find_any(sh["col"]) if sh else -1
    c_shoot_act = find_any(sh["actual_col"]) if sh else -1
    step_cols = []
    for stp in setup["steps"]:
        c = need(stp["deliverable"])
        step_cols.append((stp["key"], edit_date_before(c), find_any(stp["tat_col"]),
                          find_any(stp["actual_col"]), stp["tat"]))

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
        }
        if sh:
            o["tat"]["shoot"] = tat_of(row, c_shoot_tat, sh["tat"])
        for key, d_col, t_col, a_col, dflt in step_cols:
            edit_cell = row[d_col] if d_col > -1 else None
            agency = _is_agency(edit_cell)
            o["steps"][key] = {"date": None if agency else _day(edit_cell), "agency": agency,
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
        return {"actual": a, "start": r["inward"], "tat": r["tat"].get("shoot"), "agency": False}
    s_ = r["steps"][stg["key"]]
    start_ = r["inward"]
    if stg["start"] == "shoot":
        start_ = r["shoot"] if (r["shoot"] is not None and r["shoot"] <= today_n) else None
    act = s_["actual"]
    if act is None and s_["date"] is not None and start_ is not None:
        act = max(0, s_["date"] - start_)
    return {"actual": act, "start": start_, "tat": r["tat"].get(stg["key"]),
            "agency": act is None and s_["agency"]}


def _group_bucket(g: list[dict], stg: dict, today_n: int):
    """One style (or one SKU) -> 'c_within' | 'c_over' | 'p_within' | 'p_over' | 'agency' | None."""
    tats = [x["tat"] for x in g if x["tat"] is not None]
    if not tats:
        return None                                                    # rule 5
    tat = tats[0]
    filled = [x["actual"] for x in g if x["actual"] is not None]
    agency_n = sum(1 for x in g if x["actual"] is None and x["agency"])
    open_n = len(g) - len(filled) - agency_n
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
        return completed() if filled else "agency"                     # rules 2 and 7
    if not filled and agency_n == 0:                                   # rule 3
        mode = BLANK_ACTUAL_SKU if stg["basis"] == "SKUs" else BLANK_ACTUAL_STYLE
        return pending() if mode == "pending" else None
    if PARTIAL_STYLE == "completed":
        return completed() if filled else "agency"
    return pending()                                                   # rule 4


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
                "not_counted": 0, "tats": set(), **{k: 0 for k, _, _ in TAT_BUCKETS}}
        groups = [[r] for r in rows] if stg["basis"] == "SKUs" else list(by_style.values())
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
    return [b for b in TAT_BUCKETS if not (b[0] == "agency" and stat["key"] == "shoot")]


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
    head = ("<tr><th>Step</th><th>TAT</th><th>Counted in</th><th class='num'>Counted</th>"
            + "".join(f"<th class='num' colspan='2'>{dot(c)}{html.escape(lbl)}</th>" for _, lbl, c in TAT_BUCKETS)
            + "<th class='num'>Not counted</th></tr>")
    body = ""
    for i, s_ in enumerate(stats, start=1):
        keys = {k for k, _, _ in _buckets_for(s_)}
        cells = "".join(
            (f"<td class='num'>{s_[k]:,}</td><td class='pc'>{pct(s_[k], s_['counted'])}</td>" if k in keys
             else "<td class='num'>–</td><td class='pc'></td>") for k, _, _ in TAT_BUCKETS)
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
            f"<th class='num' colspan='2'>{dot(charts.ORANGE)}Pending</th>"
            "<th class='num'>Not counted</th></tr>")
    body = ""
    for i, s_ in enumerate(stats, start=1):
        total = s_["counted"]
        done = s_["c_within"] + s_["c_over"]
        pend = s_["p_within"] + s_["p_over"]
        ag = (f"<td class='num'>{s_['agency']:,}</td><td class='pc'>{pct(s_['agency'], total)}</td>"
              if s_["key"] != "shoot" else "<td class='num'>–</td><td class='pc'></td>")
        body += (f"<tr><td class='step'>{i}. {html.escape(s_['label'])}</td><td class='basis'>{s_['basis']}</td>"
                 f"<td class='num'>{total:,}</td>"
                 f"<td class='num'>{done:,}</td><td class='pc'>{pct(done, total)}</td>{ag}"
                 f"<td class='num'>{pend:,}</td><td class='pc'>{pct(pend, total)}</td>"
                 f"<td class='num'>{s_['not_counted']:,}</td></tr>")
    return (f"<div class='tat-table-wrap'><table class='tat-table'><thead>{head}</thead>"
            f"<tbody>{body}</tbody></table></div>")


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
tat_stats, tat_error = [], ""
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
sku_steps = [s_["label"] for s_ in tat_stats if s_["basis"] == "SKUs"]
sku_note = (" and ".join(sku_steps) + " counted in SKUs, other steps in styles") if sku_steps \
    else "counted in styles"

kpi_html = (
    f"<div class='kpi-grid' style='grid-template-columns: repeat({len(status_tiles)}, minmax(0, 1fr))'>"
    + "".join(status_tiles) + "</div>"
    + (f"<div class='kpi-section'>Turnaround vs TAT <span>· {html.escape(sku_note)} · from the Actual columns "
       "· calendar days</span></div>"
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
# Tabs
# ---------------------------------------------------------------------------
has_tat = bool(cfg.tat) and any(f"{r.deliverable}__tat_outcome" in df for r in cfg.tat)
n_overdue = int(sum((df[f"{r.deliverable}__tat_outcome"] == "Overdue").sum()
                    for r in cfg.tat if f"{r.deliverable}__tat_outcome" in df))
tab_names = ["Overview"] + ([f"TAT ({n_overdue:,} overdue)"] if has_tat else []) + [
    "Breakdowns", "Team", f"Pending ({n - n_complete:,})", f"Data quality ({len(issues):,})", "All data"]
focus = None
if has_tat:
    focus_options = {cfg.label(r.deliverable): r.deliverable for r in cfg.tat if f"{r.deliverable}__tat_outcome" in df}
    pick = st.segmented_control("Charts show TAT for", list(focus_options), default=list(focus_options)[0],
                                required=True, key=f"{tracker_name}_focus")
    focus = focus_options.get(pick) or next(iter(focus_options.values()))
    focus_label = cfg.label(focus)
TAT_NOTE = "Items completed after the TAT or without an edit date aren't shown."
tabs = st.tabs(tab_names)
tab_overview = tabs[0]
tab_tat = tabs[1] if has_tat else None
tab_break, tab_team, tab_pending, tab_quality, tab_data = tabs[-5:]

with tab_overview:
    left, right = st.columns([1.15, 1])
    if focus:
        with left:
            box = card("pipeline", "TAT status by step",
                       "Styles: completed within TAT, overdue, and pending still within TAT. " + TAT_NOTE)
            t = tk.tat_view_by_deliverable(df_style, cfg)
            show_chart(box, charts.stacked_bars(t, charts.TAT_VIEW_COLORS, value_name="styles"), "pipeline", t)
            box = card("weekly", f"{focus_label}: by inward week", "Styles grouped by the week they were inwarded.")
            t = tk.tat_view_table(df_style, focus, "inward_week").sort_index()
            tt = t.copy()
            tt.index = [d.strftime("%d %b %Y") for d in tt.index]
            show_chart(box, charts.stacked_columns(t, charts.TAT_VIEW_COLORS, "Inward week (starting Monday)", value_name="styles"), "weekly", tt)
        with right:
            box = card("category", f"{focus_label}: by super category")
            t = tk.tat_view_table(df_style, focus, "super_category")
            show_chart(box, charts.stacked_bars(t, charts.TAT_VIEW_COLORS, value_name="styles"), "category", t)
            box = card("project", f"{focus_label}: by project (shoot type)")
            t = tk.tat_view_table(df_style, focus, "project")
            show_chart(box, charts.stacked_bars(t, charts.TAT_VIEW_COLORS, value_name="styles"), "project", t)
    else:  # tracker without TAT (e.g. Video Shoot): progress by stage
        sl = tk.status_long(df, cfg)
        status_tbl = sl.pivot_table(index="Step", columns="Status", values="SKUs", aggfunc="sum", fill_value=0,
                                    observed=True)
        status_tbl = status_tbl.reindex(columns=[c for c in tk.STATUS_ORDER if c in status_tbl.columns])
        weekly = pd.concat([
            df.groupby("inward_week").size().rename("Inwarded"),
            df.groupby("shoot_week").size().rename("Shot"),
        ], axis=1, sort=True).fillna(0).astype(int).sort_index()
        wt = weekly.copy()
        wt.index = wt.index.strftime("%d %b %Y")
        with left:
            box = card("pipeline", "Pipeline status by step", "SKUs at each step: shoot first, then each deliverable.")
            show_chart(box, charts.stacked_bars(status_tbl, charts.STATUS_COLORS), "pipeline", status_tbl)
            box = card("weekly", "Inwarded vs shot, by week", "SKUs received in the studio and SKUs shot, per week.")
            show_chart(box, charts.weekly_columns(weekly), "weekly", wt)
        with right:
            box = card("category", "Progress by super category", "Complete = every deliverable done.")
            t = stage_table(df, "super_category")
            show_chart(box, charts.stacked_bars(t, charts.STAGE_COLORS), "category", t)
            box = card("project", "Progress by project (shoot type)")
            t = stage_table(df, "project")
            show_chart(box, charts.stacked_bars(t, charts.STAGE_COLORS), "project", t)

if tab_tat is not None:
    with tab_tat:
        defaults = " / ".join(f"{r.default_days:g}" for r in cfg.tat)
        start_txt = ", ".join(f"{'shoot' if r.start == 'shoot' else 'inward'} date for {cfg.label(r.deliverable)}"
                              for r in cfg.tat)
        st.markdown(
            "<p class='section-note'>Calendar days from the start date (" + html.escape(start_txt) + ") to each "
            "deliverable's Edit Date, compared with the TAT columns in the sheet "
            f"(blank TAT cells use {defaults} days). <b>TAT date</b> = start date + TAT days. "
            "<b>Overdue</b> = not done and the TAT date has passed. "
            "<b>Pending · still within TAT</b> = not done and the TAT date hasn't come yet.</p>", unsafe_allow_html=True)
        summary = tk.tat_summary(df, cfg)
        st.dataframe(summary, width="stretch", hide_index=True, column_config={
            "On-time %": st.column_config.ProgressColumn("On-time %", min_value=0, max_value=100, format="%d%%"),
        })
        c1, c2 = st.columns([1, 1.3])
        with c1:
            box = card("tat_avg", "Average days taken vs TAT",
                       "Finished deliverables with an Edit Date. The black line is the TAT target.")
            labels = {r.deliverable: cfg.label(r.deliverable) for r in cfg.tat if f"{r.deliverable}__tat_days" in df}
            avg = pd.Series({labels[d]: df.loc[df[f"{d}__tat_outcome"].isin(["On time", "Late"]), f"{d}__tat_days"].mean()
                             for d in labels})
            target = pd.Series({labels[d]: df[f"{d}__tat_target"].median() for d in labels})
            show_chart(box, charts.days_vs_target(avg, target), "tat_avg",
                       pd.DataFrame({"Average days taken": avg.round(1), "TAT (days)": target}))
        pend = tk.tat_pending(df, cfg, today)
        with c2:
            box = card("tat_due", "When pending items are due",
                       "Pending deliverables by TAT date (start date + TAT days). Orange = overdue.")
        if pend.empty:
            show_chart(box, charts.due_columns(pd.Series(dtype=int), pd.Series(dtype=str)), "tat_due")
        else:
            today_ts = pd.Timestamp(today)
            horizon = today_ts + pd.Timedelta(days=14)

            def bucket(row) -> str:
                if pd.isna(row["TAT due date"]):
                    return "Not shot yet"
                if row["Days left"] < 0:
                    return "Overdue"
                if row["TAT due date"] > horizon:
                    return "Later"
                return row["TAT due date"].strftime("%d %b")

            pend["_bucket"] = pend.apply(bucket, axis=1)
            dated = sorted({b for b in pend["_bucket"] if b not in ("Overdue", "Later", "Not shot yet")},
                           key=lambda x: pd.Timestamp(f"{x} {today_ts.year}"))
            order = (["Overdue"] if (pend["_bucket"] == "Overdue").any() else []) + dated + \
                [b for b in ("Later", "Not shot yet") if (pend["_bucket"] == b).any()]
            counts = pend["_bucket"].value_counts().reindex(order)
            hover = pend.groupby("_bucket")["Deliverable"].apply(
                lambda s: " · ".join(f"{k} {v}" for k, v in s.value_counts().items()))
            show_chart(box, charts.due_columns(counts, hover), "tat_due",
                       pd.crosstab(pend["_bucket"], pend["Deliverable"]).reindex(order))
            pend = pend.drop(columns="_bucket")

        box = card("tat_list", "Pending deliverables with TAT due dates",
                   "Most urgent first. Row numbers match the Google Sheet.")
        if pend.empty:
            box.success("Nothing pending.")
        else:
            view = box.segmented_control("Show", ["All pending", "Overdue", "Due in next 7 days", "Not shot yet"],
                                         default="All pending", key=f"{tracker_name}_tat_view")
            shown_rows = pend
            if view == "Overdue":
                shown_rows = pend[pend["Days left"] < 0]
            elif view == "Due in next 7 days":
                shown_rows = pend[pend["Days left"].between(0, 7)]
            elif view == "Not shot yet":
                shown_rows = pend[pend["TAT due date"].isna()]
            box.dataframe(shown_rows, width="stretch", hide_index=True, height=460, column_config={
                "TAT due date": st.column_config.DateColumn(format="DD-MM-YYYY"),
                "Start date": st.column_config.DateColumn(format="DD-MM-YYYY"),
                "TAT (days)": st.column_config.NumberColumn(format="%d"),
                "Days left": st.column_config.NumberColumn(format="%d", help="Negative = days past the TAT date"),
            })
            box.download_button("Download list (CSV)", shown_rows.to_csv(index=False).encode("utf-8-sig"),
                                file_name=f"{cfg.name.lower().replace(' ', '_')}_tat_due_{today:%Y%m%d}.csv",
                                mime="text/csv", icon=":material/download:")

with tab_break:
    def breakdown(dim: str, order: list | None = None) -> pd.DataFrame:
        if focus:
            return tk.tat_view_table(df_style, focus, dim, order)
        return stage_table(df, dim, order)

    colors = charts.TAT_VIEW_COLORS if focus else charts.STAGE_COLORS
    prefix = f"{focus_label}: by" if focus else "Progress by"
    c1, c2 = st.columns(2)
    with c1:
        all_verticals = breakdown("vertical")
        shown = all_verticals.head(15)
        note = (f"The {len(shown)} largest of {len(all_verticals)} verticals. The table has all of them."
                if len(all_verticals) > len(shown) else "")
        box = card("vertical", f"{prefix} vertical", note)
        show_chart(box, charts.stacked_bars(shown, colors), "vertical", all_verticals)
    with c2:
        box = card("budget", f"{prefix} budget DPT (GT / MT)")
        t = breakdown("budget", order=["GT", "MT", "GT + MT", "Not set"])
        show_chart(box, charts.stacked_bars(t, colors), "budget", t)
        box = card("ideal", f"{prefix} ideal for")
        t = breakdown("ideal_for")
        show_chart(box, charts.stacked_bars(t, colors), "ideal", t)

    if focus:
        box = card("styles", f"{focus_label}: by style",
                   "One row per style code. Sorted by the most overdue SKUs.")
        v = tk.tat_view(df, focus)
        styles = pd.DataFrame({"style": df["style"], "vertical": df["vertical"], "project": df["project"],
                               "inward": df["inward_date"], "group": v})
        table = styles.groupby("style", dropna=False).agg(
            Vertical=("vertical", "first"), Project=("project", "first"),
            SKUs=("group", "size"), First_inward=("inward", "min"))
        for g in tk.TAT_VIEW_ORDER:
            table[g] = styles.assign(hit=styles["group"].eq(g)).groupby("style", dropna=False)["hit"].sum().astype(int)
        table = table.loc[:, [c for c in table.columns if c not in tk.TAT_VIEW_ORDER or table[c].sum() > 0]]
        sort_cols = [c for c in ["Overdue", "SKUs"] if c in table.columns]
        table = table.sort_values(sort_cols, ascending=False).reset_index().rename(
            columns={"style": "Style code", "First_inward": "First inward", "SKUs": "Total SKUs"})
        table = table[[c for c in table.columns if c != "First inward"] + ["First inward"]]
        box.dataframe(table, width="stretch", hide_index=True, height=min(38 + 35 * len(table), 460),
                      column_config={"First inward": st.column_config.DateColumn(format="DD-MM-YYYY")})
    else:
        box = card("styles", "Progress by style", "One row per style code. Sorted by the most SKUs still open.")
        styles = df.groupby("style", dropna=False).agg(
            Vertical=("vertical", "first"), Project=("project", "first"), SKUs=("sku", "size"),
            Shot=("shoot_status", lambda s: int(s.isin(tk.SHOT_STATUSES).sum())),
            Complete=("stage", lambda s: int((s == "Complete").sum())),
            Inward=("inward_date", "min"),
        )
        styles["Open"] = styles["SKUs"] - styles["Complete"]
        styles["% complete"] = (styles["Complete"] / styles["SKUs"] * 100).round(0)
        styles = styles.sort_values(["Open", "SKUs"], ascending=False).reset_index().rename(columns={"style": "Style code"})
        box.dataframe(
            styles, width="stretch", hide_index=True, height=min(38 + 35 * len(styles), 460),
            column_config={
                "% complete": st.column_config.ProgressColumn("% complete", min_value=0, max_value=100, format="%d%%"),
                "Inward": st.column_config.DateColumn("First inward", format="DD-MM-YYYY"),
            },
        )

with tab_team:
    shot_df = df[df["shoot_status"].isin(tk.SHOT_STATUSES)]

    def people_counts(frame: pd.DataFrame, column: str) -> pd.Series:
        names = frame[column].map(lambda v: tk.split_people(v) or ["Not recorded"]).explode()
        return names.value_counts()

    c1, c2 = st.columns(2)
    with c1:
        box = card("crew", f"SKUs shot by {cfg.crew_label.lower()}")
        s = people_counts(shot_df, "crew")
        show_chart(box, charts.single_bars(s), "crew", s.rename("SKUs shot").to_frame())
        box = card("stylist", "SKUs shot by stylist", "A SKU styled by two stylists counts for both.")
        s = people_counts(shot_df, "stylist")
        show_chart(box, charts.single_bars(s), "stylist", s.rename("SKUs shot").to_frame())
    with c2:
        box = card("model", "SKUs shot by model", "A SKU shot with two models counts for both.")
        s = people_counts(shot_df, "model")
        show_chart(box, charts.single_bars(s), "model", s.rename("SKUs shot").to_frame())
        rows = []
        for d in cfg.deliverables:
            done = df[df[f"{d}__status"] == "Done"]
            for editor in done[f"{d}__editor"].fillna("Not recorded"):
                rows.append((editor, cfg.label(d)))
        ed = pd.DataFrame(rows, columns=["Editor", "Deliverable"])
        box = card("editor", "Deliverables marked Done, by editor",
                   "Uses the Editor Name next to each deliverable. 'Not recorded' = Done with no editor name.")
        s = ed["Editor"].value_counts() if not ed.empty else pd.Series(dtype=int)
        tbl = pd.crosstab(ed["Editor"], ed["Deliverable"]) if not ed.empty else None
        show_chart(box, charts.single_bars(s, value_name="deliverables"), "editor", tbl)

with tab_pending:
    open_df = df[df["stage"] != "Complete"].copy()
    st.markdown("<p class='section-note'>Every SKU that isn't fully complete, oldest first. "
                "Row numbers match the Google Sheet.</p>", unsafe_allow_html=True)
    counts = {"Shoot": int((open_df["stage"] == "Pending shoot").sum())}
    for d in cfg.deliverables:
        counts[cfg.label(d)] = int(open_df["waiting_for"].str.contains(cfg.label(d), regex=False).sum())
    st.markdown("".join(f"<span class='chip'>Waiting for {html.escape(k)}: <b>{v:,}</b></span>" for k, v in counts.items()),
                unsafe_allow_html=True)
    show = st.segmented_control("Show", ["All open", "Pending shoot", "In editing"], default="All open",
                                key=f"{tracker_name}_pending_view")
    if show in ("Pending shoot", "In editing"):
        open_df = open_df[open_df["stage"] == show]
    open_df = open_df.sort_values(["days_since_inward", "sheet_row"], ascending=[False, True])
    pending_view = pd.DataFrame({
        "Row in sheet": open_df["sheet_row"],
        "SKU": open_df["sku"],
        "Style": open_df["style"],
        "Waiting for": open_df["waiting_for"],
        "Days since inward": open_df["days_since_inward"],
        "Inward date": open_df["inward_date"],
        "Stage": open_df["stage"],
        "Colour": open_df["colour"],
        "Vertical": open_df["vertical"],
        "Project": open_df["project"],
        "Budget": open_df["budget"],
        "Model": open_df["model"],
        "Stylist": open_df["stylist"],
    })
    st.dataframe(pending_view, width="stretch", hide_index=True, height=520,
                 column_config={"Waiting for": st.column_config.TextColumn(width="large"),
                                "Inward date": st.column_config.DateColumn(format="DD-MM-YYYY"),
                                "Days since inward": st.column_config.NumberColumn(format="%d")})
    st.download_button("Download pending list (CSV)", pending_view.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"{cfg.name.lower().replace(' ', '_')}_pending_{today:%Y%m%d}.csv",
                       mime="text/csv", icon=":material/download:")

with tab_quality:
    st.markdown("<p class='section-note'>Rows in the sheet that need a fix. This list covers the whole "
                f"'{html.escape(cfg.sheet)}' sheet (filters don't apply). The dashboard already reads around "
                "these, but fixing them keeps the numbers right.</p>", unsafe_allow_html=True)
    if issues.empty:
        st.success("No data issues found.")
    else:
        summary = issues.groupby(["Severity", "Issue"]).size().rename("Rows").reset_index()
        st.dataframe(summary, width="stretch", hide_index=True)
        pick = st.selectbox("Show rows for", ["All issues"] + summary["Issue"].tolist(), key=f"{tracker_name}_issue")
        detail = issues if pick == "All issues" else issues[issues["Issue"] == pick]
        st.dataframe(detail, width="stretch", hide_index=True, height=420)
        st.download_button("Download issue list (CSV)", detail.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"{cfg.name.lower().replace(' ', '_')}_data_issues_{today:%Y%m%d}.csv",
                           mime="text/csv", icon=":material/download:")

with tab_data:
    export = pd.DataFrame({
        "Row in sheet": df["sheet_row"], "SKU": df["sku"], "Style code": df["style"], "Colour": df["colour"],
        "Size": df["size"], "Vertical": df["vertical"], "Super category": df["super_category"],
        "Ideal for": df["ideal_for"], "Project": df["project"], "Budget DPT": df["budget"],
        "Inward date": df["inward_date"], "Shoot status": df["shoot_status"], "Shoot date": df["shoot_date"],
        cfg.crew_label: df["crew"], "Stylist": df["stylist"], "Model": df["model"],
    })
    for d in cfg.deliverables:
        label = cfg.label(d)
        export[f"{label} status"] = df[f"{d}__status"]
        export[f"{label} edit date"] = df[f"{d}__edit_date"]
        export[f"{label} editor"] = df[f"{d}__editor"]
        export[f"{label} days from inward"] = df[f"{d}__days"]
        if f"{d}__tat_outcome" in df:
            export[f"{label} TAT (days)"] = df[f"{d}__tat_target"]
            export[f"{label} TAT result"] = df[f"{d}__tat_outcome"]
            export[f"{label} days over TAT"] = df[f"{d}__tat_days_over"]
            export[f"{label} actual (sheet)"] = df[f"{d}__tat_sheet_actual"]
    for r in cfg.tat:
        if r.deliverable not in cfg.deliverables and f"{r.deliverable}__tat_outcome" in df:  # e.g. Shoot
            label = cfg.label(r.deliverable)
            export[f"{label} TAT (days)"] = df[f"{r.deliverable}__tat_target"]
            export[f"{label} TAT result"] = df[f"{r.deliverable}__tat_outcome"]
            export[f"{label} days over TAT"] = df[f"{r.deliverable}__tat_days_over"]
            export[f"{label} actual (sheet)"] = df[f"{r.deliverable}__tat_sheet_actual"]
    if "tat_status_sheet" in df:
        export["TAT Status (sheet)"] = df["tat_status_sheet"]
    export["Stage"] = df["stage"]
    export["Waiting for"] = df["waiting_for"]
    export["Days since inward"] = df["days_since_inward"]
    export["Inward → shoot (days)"] = df["days_inward_to_shoot"]
    export["Shoot → last edit (days)"] = df["days_shoot_to_edit"]
    export["Inward → last edit (days)"] = df["days_inward_to_last_edit"]
    export["Number of assets"] = df["assets"]
    date_cols = {c: st.column_config.DateColumn(format="DD-MM-YYYY") for c in export.columns if "date" in c.lower()}
    st.markdown(f"<p class='section-note'>{len(export):,} rows after filters, cleaned (status spelling, dates, "
                "budget and names made consistent).</p>", unsafe_allow_html=True)
    st.dataframe(export, width="stretch", hide_index=True, height=560, column_config=date_cols)
    st.download_button("Download filtered data (CSV)", export.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"{cfg.name.lower().replace(' ', '_')}_{today:%Y%m%d}.csv",
                       mime="text/csv", icon=":material/download:")
