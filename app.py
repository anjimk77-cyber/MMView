import re
import json

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from datetime import date

import gspread
from google.oauth2.service_account import Credentials

# =========================================================================
# CONFIG
#
# This is the MARKETING MANAGER view app. It shares the same Google Sheet
# and the same "Customer List.xlsx" as the data-entry app (app.py) and the
# manager app. It has no Pond Details editor and no Harvest Details form.
#
# It still does NOT include the Zone-Wise Harvest breakdown, the Running
# List, or the Species-wise Pond Summary sections that the manager app
# has — it does now include Last Visit Date Report at the bottom, same as
# the manager app.
#
# This app is VIEW-ONLY for Technical Officers & Marketing Managers — it
# performs NO writes to either Google Sheet. Sales Details and All Harvest
# Details both have no delete/recycle-bin control; a row already flagged
# as removed/settled by the full manager app (Settle = 'Yes', or Harvest
# Status = 'H') stays hidden here too, but nothing on this page can set
# either flag itself. Everything here is read-only:
#   1) "📋 Enter Customer Details" — Customer / Farm selection (used only
#      to choose which farm's records to view)
#   2) "📊 All Saved Records" + "🟦 Pond Layout" — a live, read-only view
#      of that farm's data straight from the Google Sheet.
#   3) "🧾 Sales Details" — that farm's sales line items + feed order
#      status boxes.
#   4) "🌾 All Harvest Details" — every harvested row across all
#      customers/farms/ponds.
#   5) "🗓️ Last Visit Date Report" — every Customer + Farm's Status
#      (Running / FULL H), latest data-entry date and days since.
#
# Deploy this file as its own Streamlit app (its own URL/link) so the
# marketing manager gets a separate link from the data-entry app and the
# full manager app.
# =========================================================================
st.set_page_config(page_title="Shrimp FarmFlow - KMN (Marketing Manager)", layout="wide", page_icon="📊")

CUSTOMER_FILE = "Customer List.xlsx"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]

# Second Google Sheet — Sales Details. Separate spreadsheet from the
# water-quality WaterQualityData sheet above; the same service account
# must also be shared (as Viewer or Editor) on this sheet.
SALES_SHEET_ID = "1S3csAE-E_hN8vstuHR0KkeAN7yCVQTFe4AkEVlw4vQw"

# Must match app.py's COLUMN_ORDER exactly, since all three apps read/
# write the same Google Sheet. Includes the second Harvest slot (Harvest
# Date 2 / Harvest Type 2 / Harvest KG 2 / Harvest ABW 2), and the
# "Expect Harvest (KG)" / "Survival QTY" auto-calculated columns.
COLUMN_ORDER = [
    "Timestamp", "Customer", "Farm Name with Code", "Zone", "Area",
    "Pond Number", "Date", "Species Culture", "Cycle Type",
    "DOC", "Density", "Feed Per Day", "ABW",
    "Expect Harvest (KG)", "Survival QTY",
    "Issues", "Water Color", "Grade", "Remark", "Technician",
    "Harvest Date", "Harvest Type", "Harvest KG", "Harvest ABW",
    "Harvest Date 2", "Harvest Type 2", "Harvest KG 2", "Harvest ABW 2",
    "Deleted",
]

# Expected columns in the Sales Details Google Sheet. "Settle" holds the
# persisted checkbox state from the "Financial Status" tick below (blank
# or "Yes") — it's created automatically in the sheet the first time a row
# is ticked if it doesn't already exist there.
SALES_COLUMN_ORDER = [
    "Date", "Item No.", "Item Description", "Customer Code",
    "Customer Name", "Quantity", "Sales Amt", "Settle",
]

# =========================================================================
# STYLE (kept visually consistent with the other two apps)
# =========================================================================
st.markdown("""
<style>
ul[role="listbox"], div[role="listbox"] {
    width: max-content !important;
    min-width: 220px !important;
    max-width: 92vw !important;
}
[role="option"] {
    width: auto !important;
    white-space: normal !important;
    overflow: visible !important;
    text-overflow: unset !important;
    word-break: break-word !important;
}
[role="option"] * {
    white-space: normal !important;
    overflow: visible !important;
    text-overflow: unset !important;
}

@media (max-width: 700px) {
    div[data-testid="stHorizontalBlock"] {
        flex-direction: column !important;
    }
    div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
        width: 100% !important;
        min-width: 100% !important;
    }
}
</style>
""", unsafe_allow_html=True)

st.markdown("<h1 style='text-align: center;'>Shrimp FarmFlow - KMN</h1>",
            unsafe_allow_html=True)
st.subheader("KMN Aqua Services — Marketing Manager & Technician View")
st.markdown("---")

# =========================================================================
# GOOGLE SHEETS BACKEND. Entirely read-only — this app never writes to
# either Google Sheet. get_or_create_column() is kept only because
# get_worksheet()/get_sales_worksheet() below are shared helpers with the
# other apps in this family; nothing in this file calls it anymore.
# =========================================================================
def _gsheet_configured():
    return "gcp_service_account" in st.secrets and "gsheet" in st.secrets and "sheet_id" in st.secrets["gsheet"]

@st.cache_resource(show_spinner=False)
def get_worksheet():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["gsheet"]["sheet_id"]
    worksheet_name = st.secrets["gsheet"].get("worksheet_name", "WaterQualityData")
    sh = client.open_by_key(sheet_id)
    return sh.worksheet(worksheet_name)

@st.cache_resource(show_spinner=False)
def get_sales_worksheet():
    """Separate spreadsheet (Sales Details) — same service account creds,
    different spreadsheet key. Worksheet/tab name can be overridden via
    st.secrets["gsheet"]["sales_worksheet_name"] (defaults to the first
    sheet/tab in the spreadsheet if not set)."""
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sh = client.open_by_key(SALES_SHEET_ID)
    worksheet_name = st.secrets.get("gsheet", {}).get("sales_worksheet_name", "")
    if worksheet_name:
        return sh.worksheet(worksheet_name)
    return sh.sheet1

def get_or_create_column(ws, header_name):
    """Returns the 1-based column number of the given header in ws,
    creating that header (in the first empty column) if it isn't there
    yet. Used for 'Settle' (Sales Details sheet) and 'Harvest Status' /
    'Harvest Status 2' (main WaterQualityData sheet). Expands the sheet's
    column count first if the new header would land past the sheet's
    current grid width — writing past the grid is what raises gspread's
    APIError, since the underlying Sheets API rejects it."""
    headers = ws.row_values(1)
    if header_name in headers:
        return headers.index(header_name) + 1
    new_col_idx = len(headers) + 1
    if new_col_idx > ws.col_count:
        ws.add_cols(new_col_idx - ws.col_count)
    ws.update_cell(1, new_col_idx, header_name)
    return new_col_idx

def load_data():
    """Always reads fresh from the Google Sheet (no caching), so the
    marketing manager always sees the latest saved records — including
    anything just added by the data-entry app or edited directly in the
    Sheet. Soft-deleted rows (Deleted = Yes) are filtered out, same as the
    data-entry app.

    NOTE: this app never writes 'Harvest Status' / 'Harvest Status 2' —
    there is no delete/recycle-bin control on "All Harvest Details" here
    (view-only for Technical Officers & Marketing Managers). The two
    columns are still read (and still respected if a value was set by the
    full manager app elsewhere) so a harvest event hidden there is also
    hidden from this app's All Harvest Details table — but nothing here
    can set that flag itself."""
    ws = get_worksheet()
    records = ws.get_all_records()
    df = pd.DataFrame(records)
    for c in COLUMN_ORDER:
        if c not in df.columns:
            df[c] = ""
    if "Harvest Status" not in df.columns:
        df["Harvest Status"] = ""
    # "Harvest Status 2" mirrors "Harvest Status" above but flags the 2nd
    # harvest slot (Harvest Date 2 / Harvest Type 2) independently — needed
    # because All Harvest Details now shows the 1st and 2nd harvest slots
    # of the same saved record as two separate rows, and each needs its
    # own recycle-bin flag so removing one slot never touches the other.
    if "Harvest Status 2" not in df.columns:
        df["Harvest Status 2"] = ""
    # "Harvest Submitted Date" already exists as its own column in the
    # Sheet (outside COLUMN_ORDER, same as "Harvest Status") — kept here
    # so the All Harvest Details table below can offer it as a Sort by
    # option instead of it getting dropped like any other unlisted column.
    if "Harvest Submitted Date" not in df.columns:
        df["Harvest Submitted Date"] = ""
    # "WQ Special Cases" already exists as its own column in the Sheet
    # (outside COLUMN_ORDER, same pattern as above) — kept here so the
    # Pond Layout section below can show a sad-face icon/label on a pond
    # whose latest record has text in this column.
    if "WQ Special Cases" not in df.columns:
        df["WQ Special Cases"] = ""
    # "Notes" already exists as the LAST column in the Sheet (outside
    # COLUMN_ORDER, same pattern as above) — kept here so the Pond Layout
    # section below can show each pond's latest Notes above its box.
    if "Notes" not in df.columns:
        df["Notes"] = ""
    if len(df) > 0:
        df = df[COLUMN_ORDER + ["Harvest Status", "Harvest Status 2", "Harvest Submitted Date", "WQ Special Cases", "Notes"]]
    df = df.astype(str).replace("nan", "")
    if "Deleted" in df.columns:
        is_deleted = df["Deleted"].astype(str).str.strip().str.lower().isin(["yes", "true", "1"])
        df = df[~is_deleted].reset_index(drop=True)
    return df

def load_sales_data():
    """Always reads fresh from the Sales Details Google Sheet (no caching),
    same pattern as load_data() above. Also attaches each row's real sheet
    row number (_RowNumber) so a tick in the UI can be written back to the
    correct cell in the 'Settle' column."""
    ws = get_sales_worksheet()
    records = ws.get_all_records()
    df = pd.DataFrame(records)
    for c in SALES_COLUMN_ORDER:
        if c not in df.columns:
            df[c] = ""
    df["_RowNumber"] = range(2, len(df) + 2)
    if len(df) > 0:
        df = df[["_RowNumber"] + SALES_COLUMN_ORDER]
    return df

if not _gsheet_configured():
    st.error("❌ Google Sheets is not configured yet. This app needs the same "
             "`.streamlit/secrets.toml` (the `[gcp_service_account]` and `[gsheet]` sections) "
             "used by the data-entry app.")
    st.stop()

try:
    get_worksheet()
except Exception as e:
    st.error(f"❌ Could not connect to the Google Sheet. Check your secrets and sharing settings.\n\n{e}")
    st.stop()

# =========================================================================
# LOAD CUSTOMER LIST (for the Customer / Farm selectors)
# =========================================================================
@st.cache_data
def load_customer_data():
    return pd.read_excel(CUSTOMER_FILE)

try:
    customer_df = load_customer_data()
except Exception as e:
    st.error(f"❌ Could not load '{CUSTOMER_FILE}'. Make sure it's in the app folder. ({e})")
    st.stop()

REQUIRED_COLS = ["Customer Name", "Farm Name with Code", "Zone", "Area"]
missing_cols = [c for c in REQUIRED_COLS if c not in customer_df.columns]
if missing_cols:
    st.error(f"❌ 'Customer List.xlsx' is missing required column(s): {', '.join(missing_cols)}")
    st.stop()

for _col in REQUIRED_COLS:
    customer_df[_col] = customer_df[_col].apply(
        lambda v: "" if pd.isna(v) else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v))
    )

all_customers = sorted(customer_df["Customer Name"].replace("", pd.NA).dropna().unique().tolist())

# ---- Current-season helpers -------------------------------------------------
# A pond can be re-stocked after a Full H (new season) while its old rows stay
# in the Sheet. Full H is detected on the pond's LATEST row only, but Partial H
# used to be detected across ALL rows ever saved — so after a new season started
# the old season's Partial H made the pond show as Partial H again.
# These helpers cut a pond's history at its LAST Full H: only rows saved AFTER
# it belong to the current season. Rows are ordered by Timestamp (not Date) so a
# new-season row entered on the same day as the Full H still sorts after it.
def _current_season_rows(group):
    """Rows of one pond AFTER its last Full H (i.e. the current season)."""
    g = group.sort_values("Timestamp", kind="mergesort").reset_index(drop=True)
    full_flag = (
        g["Harvest Type"].astype(str).str.lower().str.contains("full")
        | g["Harvest Type 2"].astype(str).str.lower().str.contains("full")
    )
    full_positions = [i for i, f in enumerate(full_flag.tolist()) if f]
    if full_positions:
        g = g.iloc[full_positions[-1] + 1:]
    return g

def _has_partial_current_season(group):
    """True if the pond recorded a Partial H in its current season."""
    g = _current_season_rows(group)
    return bool((
        g["Harvest Type"].astype(str).str.lower().str.contains("partial")
        | g["Harvest Type 2"].astype(str).str.lower().str.contains("partial")
    ).any())

# =========================================================================
# STEP 1: "Enter Customer Details" — Customer / Farm selection.
# For the marketing manager this is just a filter to choose whose records
# to view — there is no data entry after this, only the read-only tables
# below.
# =========================================================================
st.subheader("📋 Enter Customer Details")

col1, col2 = st.columns(2)
with col1:
    customer = st.selectbox("Customer Name *", all_customers, key="customer_select")

farm_options = sorted(
    customer_df.loc[customer_df["Customer Name"] == customer, "Farm Name with Code"]
    .dropna().unique().tolist()
)
if not farm_options:
    farm_options = ["-- No farms found for this customer --"]

with col2:
    farm = st.selectbox("Farm Name with Code *", farm_options, key=f"farm_select_{customer}")

farm_row_match = customer_df[
    (customer_df["Customer Name"] == customer) & (customer_df["Farm Name with Code"] == farm)
]
if len(farm_row_match) > 0 and "Marketing Manager" in customer_df.columns:
    mm = farm_row_match.iloc[0].get("Marketing Manager", "")
    if str(mm).strip():
        st.caption(f"Marketing Manager: {mm}")

# The Customer Code / Customer ID for the selected farm (used below to
# filter the Sales Details sheet). "Customer List.xlsx" may store this
# under any of a few likely column names — the first one that exists and
# has a non-blank value for this row wins.
_CUSTOMER_CODE_COLUMN_CANDIDATES = [
    "Customer Code", "Customer ID", "Customer Code with Code", "Code", "Cust Code",
]
selected_customer_code = ""
if len(farm_row_match) > 0:
    for _cand in _CUSTOMER_CODE_COLUMN_CANDIDATES:
        if _cand in customer_df.columns:
            _val = str(farm_row_match.iloc[0].get(_cand, "")).strip()
            if _val and _val.lower() != "nan":
                selected_customer_code = _val
                break

# =========================================================================
# ALL SAVED RECORDS — read-only, straight from the Google Sheet, for the
# selected Customer + Farm across every pond.
# =========================================================================
st.markdown("---")
st.markdown(f"#### 📊 All Saved Records — {farm}")

if st.button("🔄 Refresh"):
    st.rerun()

# Hidden by default — tick this to show the full "All Saved Records"
# table below. The totals / Pond Layout sections further down are
# unaffected and still show either way.
show_all_saved_records = st.checkbox(
    "Show All Saved Records table", value=False, key="show_all_saved_records"
)

df_farm_summary = load_data()
_farm_required = {"Customer", "Farm Name with Code"}
if len(df_farm_summary) > 0 and _farm_required.issubset(df_farm_summary.columns):
    df_farm_summary = df_farm_summary[
        (df_farm_summary["Customer"] == customer) & (df_farm_summary["Farm Name with Code"] == farm)
    ].copy()
else:
    df_farm_summary = pd.DataFrame(columns=COLUMN_ORDER)

# Initialized here (before the branch below) so both are always defined —
# even when this farm has no saved records yet — since the Sales Details
# section further down the page reads total_density_by_species to compute
# the NANAMI/EGO feed "Do not exceed" limits.
total_expect_harvest_kg = None
total_density_by_species = {}
# Same as total_density_by_species but INCLUDES Full H ponds. Used only
# for the NANAMI / EGO feed "Do not exceed" limits in Sales Details.
total_density_for_feed_limit_by_species = {}

if len(df_farm_summary) > 0:
    if "Date" in df_farm_summary.columns:
        df_farm_summary["_ParsedDate"] = pd.to_datetime(df_farm_summary["Date"], errors="coerce")

        # Latest saved record per pond — shared basis for both totals below.
        _latest_per_pond = None
        if "Pond Number" in df_farm_summary.columns:
            _latest_per_pond = (
                df_farm_summary.dropna(subset=["_ParsedDate"])
                .sort_values("_ParsedDate")
                .groupby("Pond Number", as_index=False)
                .last()
            )

        # Total Expect Harvest (KG) for the farm = each pond's MOST RECENT
        # saved record's "Expect Harvest (KG)" value, summed across every
        # pond on this farm (not every historical row, which would double
        # count a pond's earlier daily estimates). Same logic as app.py.
        if _latest_per_pond is not None and "Expect Harvest (KG)" in df_farm_summary.columns:
            _harvest_vals = pd.to_numeric(_latest_per_pond["Expect Harvest (KG)"], errors="coerce").dropna()
            if len(_harvest_vals) > 0:
                total_expect_harvest_kg = float(_harvest_vals.sum())

        # Total Density for the farm = each pond's MOST RECENT saved
        # record's "Density" value, summed across every pond on this farm
        # EXCEPT ponds whose latest record shows a Full Harvest (checking
        # Harvest Type 2 first, then Harvest Type — same "2nd slot wins"
        # rule used by the Pond Layout section below). Split out per
        # Species Culture (e.g. Vannamei ponds get their own total,
        # separate from Monodon ponds) instead of one combined number,
        # since a farm can be running more than one species at once.
        if _latest_per_pond is not None and "Density" in df_farm_summary.columns:
            def _is_pond_full_h_for_density(prow):
                _t = str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()
                return "full" in _t.lower()

            _not_full_h_mask = ~_latest_per_pond.apply(_is_pond_full_h_for_density, axis=1)
            _density_pool = _latest_per_pond.loc[_not_full_h_mask].copy()
            _density_pool["Density"] = pd.to_numeric(_density_pool["Density"], errors="coerce")
            _density_pool = _density_pool.dropna(subset=["Density"])
            if len(_density_pool) > 0:
                if "Species Culture" in _density_pool.columns:
                    _density_species_label = (
                        _density_pool["Species Culture"].astype(str).str.strip().replace("", "Unspecified")
                    )
                else:
                    _density_species_label = pd.Series("Unspecified", index=_density_pool.index)
                total_density_by_species = (
                    _density_pool.groupby(_density_species_label)["Density"].sum().to_dict()
                )

            # ---- Feed-limit density: same idea, but Full H ponds are NOT excluded.
            _feed_limit_pool = _latest_per_pond.copy()
            _feed_limit_pool["Density"] = pd.to_numeric(_feed_limit_pool["Density"], errors="coerce")
            _feed_limit_pool = _feed_limit_pool.dropna(subset=["Density"])
            if len(_feed_limit_pool) > 0:
                if "Species Culture" in _feed_limit_pool.columns:
                    _feed_limit_species_label = (
                        _feed_limit_pool["Species Culture"].astype(str).str.strip().replace("", "Unspecified")
                    )
                else:
                    _feed_limit_species_label = pd.Series("Unspecified", index=_feed_limit_pool.index)
                total_density_for_feed_limit_by_species = (
                    _feed_limit_pool.groupby(_feed_limit_species_label)["Density"].sum().to_dict()
                )

        sort_cols = [c for c in ["Pond Number"] if c in df_farm_summary.columns] + ["_ParsedDate"]
        df_farm_summary = df_farm_summary.sort_values(by=sort_cols).drop(columns=["_ParsedDate"])

    # "DOC Today" = this row's saved DOC + however many days have passed
    # between its Date and today (i.e. what the DOC would be right now).
    # It's a live, always-changing number rather than something actually
    # saved in the Sheet, so it's shown in red/bold to stand out. Rows
    # whose Cycle Type is "Soon to be" haven't actually started yet, so
    # DOC Today just stays 0 for them instead of counting elapsed days.
    # A row whose Harvest Type (checking the more recent Harvest Type 2
    # first, then Harvest Type) says "Full" instead STOPS ADVANCING at
    # that row's Full Harvest date — the pond was fully harvested there,
    # so DOC Today shouldn't keep counting up to today.
    def _compute_doc_today(row):
        if str(row.get("Cycle Type") or "").strip() == "Soon to be":
            return "0"
        parsed = pd.to_datetime(row.get("Date"), errors="coerce")
        if pd.isna(parsed):
            return ""
        try:
            doc_num = int(float(row.get("DOC")))
        except (TypeError, ValueError):
            return ""
        _t2 = str(row.get("Harvest Type 2", "")).strip().lower()
        _t1 = str(row.get("Harvest Type", "")).strip().lower()
        _full_harvest_date_str = ""
        if "full" in _t2:
            _full_harvest_date_str = str(row.get("Harvest Date 2", "")).strip()
        elif "full" in _t1:
            _full_harvest_date_str = str(row.get("Harvest Date", "")).strip()
        if _full_harvest_date_str:
            _full_harvest_date = pd.to_datetime(_full_harvest_date_str, errors="coerce")
            if pd.notna(_full_harvest_date):
                return str(doc_num + (_full_harvest_date - parsed).days)
        days_passed = (pd.Timestamp(date.today()) - parsed).days
        return str(doc_num + days_passed)

    df_farm_summary["DOC Today"] = df_farm_summary.apply(_compute_doc_today, axis=1)

    # "Survival Rate" = Survival QTY expressed as a percentage of the
    # pond's stocked Density for that row (Survival QTY / Density * 100).
    # Density here is treated as the stocking count for the pond (same
    # value shown as "Stocking Density" in the Pond Layout cards below),
    # so this reads as "what fraction of what was stocked is still
    # estimated to be alive". Blank/zero/non-numeric Density or Survival
    # QTY leaves the cell blank rather than showing a divide-by-zero or
    # bogus value.
    def _compute_survival_rate(row):
        density_val = pd.to_numeric(row.get("Density"), errors="coerce")
        survival_qty_val = pd.to_numeric(row.get("Survival QTY"), errors="coerce")
        if pd.isna(density_val) or density_val <= 0 or pd.isna(survival_qty_val):
            return ""
        return f"{(survival_qty_val / density_val) * 100:,.2f}%"

    df_farm_summary["Survival Rate"] = df_farm_summary.apply(_compute_survival_rate, axis=1)

    _farm_display_cols = ["Pond Number", "Date", "Species Culture", "Cycle Type", "DOC", "DOC Today", "Density",
                           "Feed Per Day", "ABW", "Expect Harvest (KG)", "Survival QTY", "Survival Rate",
                           "Issues", "Water Color", "Grade", "Remark", "Technician",
                           "Harvest Date", "Harvest Type", "Harvest KG", "Harvest ABW",
                           "Harvest Date 2", "Harvest Type 2", "Harvest KG 2", "Harvest ABW 2"]
    _farm_display_cols = [c for c in _farm_display_cols if c in df_farm_summary.columns]

    # st.dataframe has no way to color/bold an individual column's text, so
    # this one table is rendered as a plain HTML table instead ("All Harvest
    # Details" below keeps using st.dataframe as before).
    def _escape_html(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def _render_highlighted_table(df, cols, highlight_col, highlight_style="color:red;font-weight:bold;"):
        header_html = "".join(
            f"<th style='padding:6px 10px;border-bottom:2px solid #ccc;text-align:left;white-space:nowrap;'>{_escape_html(c)}</th>"
            for c in cols
        )
        rows_html = ""
        for _, r in df.iterrows():
            cells_html = ""
            for c in cols:
                cell_style = "padding:6px 10px;border-bottom:1px solid #eee;white-space:nowrap;"
                if c == highlight_col:
                    cell_style += highlight_style
                cells_html += f"<td style='{cell_style}'>{_escape_html(r.get(c, ''))}</td>"
            rows_html += f"<tr>{cells_html}</tr>"
        return (
            "<div style='overflow-x:auto; width:100%;'>"
            "<table style='width:100%; border-collapse:collapse; font-size:0.9rem;'>"
            f"<thead><tr>{header_html}</tr></thead>"
            f"<tbody>{rows_html}</tbody>"
            "</table></div>"
        )

    if show_all_saved_records:
        st.markdown(
            _render_highlighted_table(df_farm_summary, _farm_display_cols, "DOC Today"),
            unsafe_allow_html=True,
        )
        st.caption(f"{len(df_farm_summary)} saved record(s) across all ponds for {farm}.")

    if total_density_by_species:
        for _density_species, _density_val in total_density_by_species.items():
            st.markdown(
                f"**🧮 {_density_species} Ponds Total Density — {farm}: {_density_val:,.2f}**"
            )
        st.caption(
            "(sum of each pond's latest Density, excluding ponds at Full Harvest, split by Species Culture)"
        )

    if total_expect_harvest_kg is not None:
        st.markdown(
            f"**🌾 Total Expect Harvest (KG) — {farm}: {total_expect_harvest_kg:,.2f} kg** "
            "(sum of each pond's latest Expect Harvest (KG) estimate)"
        )

    # =========================================================================
    # POND LAYOUT — one card per Pond Number (using that pond's most recent
    # saved record). This combines the interactive colored-box "Pond
    # Layout" with the extra detail fields shown on the printable "Farm
    # Overview Report" pond cards in the full manager app: alongside the
    # big DOC Today / Full H / Soon to be status and the WQ Special Cases
    # flag + Total Harvest KG, each card now also shows Stocking Density,
    # L.V.D (that pond's own saved Date), Feed/Day, ABW, and an
    # Expecting Harvest (KG) / Harvest Weight line — same fields, same
    # "2nd harvest slot wins" and combined-harvest-KG parsing rules used
    # by the full manager app's Pond Layout + Farm Overview Report.
    # =========================================================================
    if "Pond Number" in df_farm_summary.columns and "DOC Today" in df_farm_summary.columns:
        st.markdown("---")
        st.markdown(f"#### 🟦 Pond Layout — {farm}")

        _pond_latest = (
            df_farm_summary.assign(_PondSortDate=pd.to_datetime(df_farm_summary["Date"], errors="coerce"))
            .dropna(subset=["_PondSortDate"])
            .sort_values("_PondSortDate")
            .groupby("Pond Number", as_index=False)
            .last()
            .sort_values("Pond Number")
        )

        def _escape_html_pond(v):
            return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

        def _pond_harvest_type(prow):
            return str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()

        # A pond keeps showing Partial H if it had a Partial harvest in its
        # CURRENT SEASON (rows after its last Full H) — not just its most
        # recent row (daily entries often leave Harvest Type blank after the
        # harvest day). An older season's Partial H no longer carries over
        # once the pond is re-stocked after a Full H.
        # Full H intentionally does NOT carry forward this way — it only
        # reflects the pond's latest record, same as before.
        _partial_history_by_pond = {
            _pn: _has_partial_current_season(_g)
            for _pn, _g in df_farm_summary.groupby("Pond Number")
        }

        # Latest NOTES per pond (the Sheet's last column, "Notes") — the most
        # recent saved record for that pond that actually has text in Notes.
        # Shown above each pond's box in the loop below. A pond with no Notes
        # text on any record simply has no entry here and shows nothing.
        _latest_notes_by_pond = {}
        if "Notes" in df_farm_summary.columns:
            _notes_src = df_farm_summary.assign(
                _NotesSortDate=pd.to_datetime(df_farm_summary["Date"], errors="coerce")
            )
            _notes_src = _notes_src[
                _notes_src["Notes"].astype(str).str.strip().replace("nan", "") != ""
            ]
            if len(_notes_src) > 0:
                _notes_src = _notes_src.sort_values("_NotesSortDate", kind="mergesort", na_position="first")
                _latest_notes_by_pond = (
                    _notes_src.groupby("Pond Number")["Notes"].last().astype(str).str.strip().to_dict()
                )

        # A Harvest KG / Harvest KG 2 cell is normally a plain number for a
        # single pond. But when a Partial (or Full) Harvest is done across
        # several ponds at once (e.g. Ponds 1 and 2 harvested together), the
        # user enters the COMBINED total with the pond count in parentheses,
        # e.g. "2000 (2)" — meaning 2000 kg total split across 2 ponds, and
        # that same combined value is saved on EACH of those ponds' own
        # rows. So this returns each pond's PER-POND share (2000 / 2 = 1000)
        # instead of counting the full combined figure for every pond
        # involved. Plain numeric values (no parentheses) are returned
        # as-is; unparseable values return NaN. Same parser used by the
        # full manager app's Pond Layout / Farm Overview Report.
        def _parse_pond_harvest_kg(raw_value):
            _s = str(raw_value).strip()
            if not _s:
                return float("nan")
            _match = re.match(r"^([\d,]+(?:\.\d+)?)\s*\(\s*(\d+)\s*\)\s*$", _s)
            if _match:
                _total = pd.to_numeric(_match.group(1).replace(",", ""), errors="coerce")
                _count = pd.to_numeric(_match.group(2), errors="coerce")
                if pd.notna(_total) and pd.notna(_count) and _count > 0:
                    return _total / _count
                return float("nan")
            return pd.to_numeric(_s.replace(",", ""), errors="coerce")

        # Total Harvest KG per pond — summed across EVERY saved record for
        # that pond (not just its latest one), so a pond that had one or
        # more Partial H harvests and then later a Full H harvest gets both
        # added together. Each row can contribute from both harvest slots
        # (Harvest KG / Harvest KG 2) whenever that slot's own Harvest Type
        # is filled in — a slot with a KG value but no Type text is skipped,
        # same "Type must say something" guard used elsewhere in this file.
        def _harvest_kg_sum_row(row):
            _row_total = 0.0
            _t1 = str(row.get("Harvest Type", "")).strip()
            _kg1 = _parse_pond_harvest_kg(row.get("Harvest KG", ""))
            if _t1 and pd.notna(_kg1):
                _row_total += _kg1
            _t2 = str(row.get("Harvest Type 2", "")).strip()
            _kg2 = _parse_pond_harvest_kg(row.get("Harvest KG 2", ""))
            if _t2 and pd.notna(_kg2):
                _row_total += _kg2
            return _row_total

        # Pond Layout only: the "Total: X KG" shown on a card counts the harvests
        # of the pond's CURRENT season only, so a restocked pond doesn't carry
        # the previous season's harvest total.
        #   * pond still has its latest row at Full H -> the season that just
        #     ended (rows after the previous Full H, up to and including this one)
        #   * new rows exist after the last Full H     -> only those new rows
        #   * pond never had a Full H                  -> all its rows
        def _display_season_rows(group):
            g = group.sort_values("Timestamp", kind="mergesort").reset_index(drop=True)
            _full_flag = (
                g["Harvest Type"].astype(str).str.lower().str.contains("full")
                | g["Harvest Type 2"].astype(str).str.lower().str.contains("full")
            )
            _full_pos = [i for i, f in enumerate(_full_flag.tolist()) if f]
            if not _full_pos:
                return g
            if _full_pos[-1] == len(g) - 1:
                _start = _full_pos[-2] + 1 if len(_full_pos) > 1 else 0
                return g.iloc[_start:]
            return g.iloc[_full_pos[-1] + 1:]

        _total_harvest_kg_by_pond = {
            _pn: sum(_harvest_kg_sum_row(_r) for _, _r in _display_season_rows(_g).iterrows())
            for _pn, _g in df_farm_summary.groupby("Pond Number")
        }

        def _pond_status(prow):
            _pond_no_status = prow.get("Pond Number", "")
            _h_type_lower = _pond_harvest_type(prow).lower()
            _has_partial_history = bool(_partial_history_by_pond.get(_pond_no_status, False))
            if "full" in _h_type_lower:
                return "Full H"
            elif "partial" in _h_type_lower or _has_partial_history:
                return "Partial H"
            elif str(prow.get("Cycle Type", "")).strip() == "Soon to be":
                return "Soon to be"
            else:
                return "Running"

        def _pond_box_color(prow):
            _status = _pond_status(prow)
            if _status == "Partial H":
                return "#fff3cd"  # yellow — Partial Harvest
            elif _status == "Full H":
                return "#d4edda"  # green — Full Harvest
            elif _status == "Soon to be":
                return "#e2e2e2"  # gray — cycle hasn't started yet
            else:
                return "#eaf4ff"  # default blue — no harvest yet

        def _species_letter(prow):
            _species = str(prow.get("Species Culture", "")).strip().lower()
            if "vannamei" in _species:
                return "V"
            elif "monodon" in _species:
                return "M"
            else:
                return ""

        _pond_boxes_html = ""
        for _, _prow in _pond_latest.iterrows():
            _pond_no = _escape_html_pond(_prow.get("Pond Number", ""))
            _box_color = _pond_box_color(_prow)
            _status_box = _pond_status(_prow)

            # Latest Notes for this pond (Sheet's last column) — shown ABOVE
            # the pond box. Empty when the pond has no Notes text.
            _notes_val = str(_latest_notes_by_pond.get(_prow.get("Pond Number", ""), "")).strip()
            _notes_html = (
                "<div style='width:210px;box-sizing:border-box;margin-bottom:4px;padding:4px 6px;"
                "background:#fffbe6;border:1px solid #e6c200;border-radius:6px;font-size:0.8rem;"
                "color:#333;text-align:left;line-height:1.3;word-break:break-word;'>"
                f"{_escape_html_pond(_notes_val)}</div>"
                if _notes_val and _notes_val.lower() != "nan" else ""
            )

            # Sad-face icon shown in the top-right corner of the box when
            # this pond's latest saved record has any text in the
            # "WQ Special Cases" column, plus the same text repeated as a
            # small label under the box (same pattern as the full manager
            # app's Pond Layout).
            _wq_special_val = str(_prow.get("WQ Special Cases", "")).strip()
            _wq_special_icon_html = (
                "<div style='position:absolute;top:2px;right:4px;font-size:1.3rem;line-height:1;' "
                "title='WQ Special Case'>🫨</div>"
                if _wq_special_val else ""
            )
            _wq_special_text_html = (
                f"<div style='font-size:0.85rem;color:#b45309;text-align:center;"
                f"max-width:190px;margin-top:2px;'>🫨 {_escape_html_pond(_wq_special_val)}</div>"
                if _wq_special_val else ""
            )

            # ---- Farm-Overview-style detail lines shown on every card:
            # Stocking Density, L.V.D (this pond's own saved Date),
            # Feed/Day, ABW.
            _density_val = pd.to_numeric(_prow.get("Density", ""), errors="coerce")
            _density_str = f"{_density_val:,.0f}" if pd.notna(_density_val) else "-"
            _lvd_str = _escape_html_pond(str(_prow.get("Date", "")).strip() or "-")
            _feed_day_str = _escape_html_pond(_prow.get("Feed Per Day", "") or "-")
            _abw_str = _escape_html_pond(_prow.get("ABW", "") or "-")
            _extra_details_html = (
                "<div style='font-size:0.85rem;color:#333;text-align:left;width:100%;"
                "padding:0 8px;margin-top:4px;line-height:1.4;'>"
                f"<div>Stocking Density - {_density_str}</div>"
                f"<div>L.V.D - {_lvd_str}</div>"
                f"<div>Feed/Day - {_feed_day_str} &nbsp;|&nbsp; ABW - {_abw_str}</div>"
                "</div>"
            )

            # Issues (from this pond's latest saved record) — shown at the
            # bottom inside the box as "Disease: <issue>", with the issue
            # text in red. Stays empty when the latest record has no Issues.
            _issues_val = str(_prow.get("Issues", "")).strip()
            _issues_html = (
                "<div style='margin-top:auto;width:100%;text-align:center;font-size:0.85rem;"
                "font-weight:bold;border-top:1px dashed #bbb;padding-top:3px;'>"
                "<span style='color:#333;'></span>"
                f"<span style='color:red;'>{_escape_html_pond(_issues_val)}</span></div>"
                if _issues_val and _issues_val.lower() != "nan" else ""
            )

            if _status_box == "Full H":
                # Full H ponds: show "Full H" + its Harvest Date, plus the
                # pond's Total Harvest KG (all harvests summed) instead of
                # DOC Today.
                _h_date = str(_prow.get("Harvest Date 2", "")).strip() or str(_prow.get("Harvest Date", "")).strip()
                _h_date = _escape_html_pond(_h_date or "-")
                _total_kg_box = _total_harvest_kg_by_pond.get(_prow.get("Pond Number", ""), 0)
                _total_kg_html = (
                    f"<div style='font-size:0.75rem;color:#333;'>Total: {_total_kg_box:,.2f} KG</div>"
                    if _total_kg_box else ""
                )
                _box_middle_html = (
                    "<div style='font-size:1.2rem;font-weight:bold;color:red;'>Full H</div>"
                    f"<div style='font-size:0.75rem;color:#333;'>Harvest Date - {_h_date}</div>"
                    f"{_total_kg_html}"
                )
            elif _status_box == "Soon to be":
                # Soon to be ponds: show "Soon to be" instead of DOC Today,
                # matching the gray box color already assigned by
                # _pond_box_color() for this status.
                _box_middle_html = (
                    "<div style='font-size:1.1rem;font-weight:bold;color:#555;'>Soon to be</div>"
                )
            else:
                # Running / Partial H ponds: keep showing the DOC Today
                # number, but the label under it now shows the pond's
                # Started Date (today's date minus DOC Today days) instead
                # of the literal "DOC Today" text. Partial H ponds
                # additionally show the pond's Total Harvest KG (all
                # harvests summed so far) — Running ponds have no harvest
                # yet, so this stays blank for them.
                if _status_box == "Partial H":
                    _total_kg_box = _total_harvest_kg_by_pond.get(_prow.get("Pond Number", ""), 0)
                    _total_kg_html = (
                        f"<div style='font-size:0.7rem;color:#333;'>Total: {_total_kg_box:,.2f} KG</div>"
                        if _total_kg_box else ""
                    )
                else:
                    _total_kg_html = ""

                _doc_today_raw = _prow.get("DOC Today", "")
                _doc_today_val = _escape_html_pond(_doc_today_raw or "-")
                try:
                    _started_date = (
                        pd.Timestamp(date.today()) - pd.Timedelta(days=int(float(_doc_today_raw)))
                    ).strftime("%Y-%m-%d")
                except (TypeError, ValueError):
                    _started_label = "Started on ---"
                    _started_date = None
                if _started_date is not None:
                    _started_label = f"Started on {_started_date}"
                _box_middle_html = (
                    f"<div style='font-size:1.4rem;font-weight:bold;color:red;'>{_doc_today_val}</div>"
                    f"<div style='font-size:0.7rem;color:#777;'>{_escape_html_pond(_started_label)}</div>"
                    f"{_total_kg_html}"
                )

            # Expecting Harvest (KG) / Harvest Weight line — same label
            # switch and "2nd slot wins" rule used by the full manager
            # app's printable Farm Overview Report pond cards. Uses the
            # same _parse_pond_harvest_kg() parser as the "Total: X KG"
            # line above — a plain pd.to_numeric() here would fail on a
            # combined-harvest value like "3500 (2)" (3500kg split across
            # 2 ponds) and silently show "-" even though a real number was
            # saved, which is why Harvest Weight could show "-" while
            # Total still showed the correct figure.
            if _status_box == "Full H":
                _t2_expect = str(_prow.get("Harvest Type 2", "")).strip().lower()
                _kg2_expect = _parse_pond_harvest_kg(_prow.get("Harvest KG 2", ""))
                _kg1_expect = _parse_pond_harvest_kg(_prow.get("Harvest KG", ""))
                _harvest_kg_val = _kg2_expect if ("full" in _t2_expect and pd.notna(_kg2_expect)) else _kg1_expect
                _expect_label = "Harvest Weight"
                _expect_val = f"{_harvest_kg_val:,.2f} KG" if pd.notna(_harvest_kg_val) else "-"
            elif _status_box == "Soon to be":
                _expect_label = "Expecting Harvest"
                _expect_val = "-"
            else:
                _expect_label = "Expecting Harvest"
                _expect_kg = pd.to_numeric(_prow.get("Expect Harvest (KG)", ""), errors="coerce")
                _expect_val = f"{_expect_kg:,.2f} KG" if pd.notna(_expect_kg) else "-"

            _expect_html = (
                "<div style='font-size:0.85rem;color:#333;text-align:center;width:100%;margin-top:4px;"
                "border-top:1px dashed #bbb;padding-top:3px;'>"
                f"<b>{_expect_label}:</b> {_escape_html_pond(_expect_val)}</div>"
            )

            # Survival Rate line — Survival QTY as a percentage of this
            # pond's Density (Survival QTY / Density * 100), placed right
            # after the Expecting Harvest / Harvest Weight line above.
            # Blank/zero/non-numeric Density or Survival QTY shows "-"
            # instead of a divide-by-zero or bogus value.
            _density_for_survival = pd.to_numeric(_prow.get("Density", ""), errors="coerce")
            _survival_qty_val = pd.to_numeric(_prow.get("Survival QTY", ""), errors="coerce")
            if pd.notna(_density_for_survival) and _density_for_survival > 0 and pd.notna(_survival_qty_val):
                _survival_rate_str = f"{(_survival_qty_val / _density_for_survival) * 100:,.2f}%"
            else:
                _survival_rate_str = "-"
            _survival_rate_html = (
                "<div style='font-size:0.85rem;color:#333;text-align:center;width:100%;margin-top:2px;'>"
                f"<b>Survival Rate:</b> {_escape_html_pond(_survival_rate_str)}</div>"
            )

            _species_label = _species_letter(_prow)
            _species_html = (
                f"<div style='font-size:0.75rem;font-weight:bold;color:#444;margin-top:2px;'>{_species_label}</div>"
                if _species_label else ""
            )

            _pond_boxes_html += (
                "<div style='display:flex;flex-direction:column;align-items:center;margin:6px;'>"
                f"{_notes_html}"
                f"<div style='position:relative;width:210px;min-height:175px;border:2px solid #333;"
                "border-radius:6px;display:flex;flex-direction:column;align-items:center;"
                f"justify-content:flex-start;padding:8px 0;background:{_box_color};'>"
                f"{_wq_special_icon_html}"
                f"<div style='font-size:0.8rem;color:#555;'>Pond {_pond_no}</div>"
                f"{_box_middle_html}"
                f"{_expect_html}"
                f"{_survival_rate_html}"
                f"{_extra_details_html}"
                f"{_issues_html}"
                "</div>"
                f"{_species_html}"
                f"{_wq_special_text_html}"
                "</div>"
            )

        st.markdown(
            "<div style='display:flex;gap:18px;justify-content:center;margin-bottom:8px;font-size:0.85rem;'>"
            "<div><span style='display:inline-block;width:14px;height:14px;background:#eaf4ff;"
            "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Running</div>"
            "<div><span style='display:inline-block;width:14px;height:14px;background:#fff3cd;"
            "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Partial H</div>"
            "<div><span style='display:inline-block;width:14px;height:14px;background:#d4edda;"
            "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Full H</div>"
            "</div>",
            unsafe_allow_html=True,
        )

        st.markdown(
            f"<div style='display:flex;flex-wrap:wrap;justify-content:center;'>{_pond_boxes_html}</div>",
            unsafe_allow_html=True,
        )
else:
    st.info(f"No saved records yet for {farm}.")


# =========================================================================
# 3D FARM WALK — separate interactive game-style section.
# Uses the currently selected farm's latest pond records. It is intentionally
# illustrative (not GPS/survey accurate): pond blocks are arranged by Area
# and connected by a navigable road network. No Google Sheet writes occur.
# =========================================================================
st.markdown("---")
st.markdown(f"#### 🎮 3D Farm Walk — {farm}")
st.caption(
    "Explore a colourful, animated 3D farm. Use WASD / arrow keys to walk, "
    "drag the mouse to look around, or use the on-screen controls. Click a pond to visit it."
)

_walk_rows = pd.DataFrame()
if len(df_farm_summary) > 0 and "Pond Number" in df_farm_summary.columns:
    _walk_source = df_farm_summary.copy()
    _walk_source["_WalkDate"] = pd.to_datetime(_walk_source.get("Date", ""), errors="coerce")
    _walk_rows = (
        _walk_source.sort_values("_WalkDate", kind="mergesort")
        .groupby("Pond Number", as_index=False)
        .last()
        .sort_values(["Area", "Pond Number"], kind="mergesort")
    )

_walk_ponds = []
for _, _wr in _walk_rows.iterrows():
    _wt2 = str(_wr.get("Harvest Type 2", "")).strip()
    _wt1 = str(_wr.get("Harvest Type", "")).strip()
    _htype = _wt2 or _wt1
    _cycle = str(_wr.get("Cycle Type", "")).strip()
    if "full" in _htype.lower():
        _wstatus = "Full H"
    elif "partial" in _htype.lower():
        _wstatus = "Partial H"
    elif _cycle == "Soon to be":
        _wstatus = "Soon to be"
    else:
        _wstatus = "Running"

    _species = str(_wr.get("Species Culture", "")).strip()
    _species_lower = _species.lower()
    _letter = "V" if "vannamei" in _species_lower else ("M" if "monodon" in _species_lower else "")
    _walk_ponds.append({
        "pond": str(_wr.get("Pond Number", "")).strip(),
        "area": str(_wr.get("Area", "")).strip() or "Main Area",
        "species": _species,
        "letter": _letter,
        "status": _wstatus,
        "doc": str(_wr.get("DOC Today", _wr.get("DOC", ""))).strip(),
        "expected": str(_wr.get("Expect Harvest (KG)", "")).strip(),
        "density": str(_wr.get("Density", "")).strip(),
        "feed": str(_wr.get("Feed Per Day", "")).strip(),
        "abw": str(_wr.get("ABW", "")).strip(),
        "survival": str(_wr.get("Survival Rate", "")).strip(),
        "date": str(_wr.get("Date", "")).strip(),
        "issues": str(_wr.get("Issues", "")).strip(),
    })

if not _walk_ponds:
    st.info("No pond records are available for this farm yet. Add pond records to see them in the 3D walk.")
else:
    _walk_areas = sorted({p["area"] for p in _walk_ponds})
    _walk_payload = json.dumps(_walk_ponds, ensure_ascii=False).replace("</", "<\\/")
    _walk_html = r"""
    <div id="kmn3d-wrap">
      <div id="kmn3d-canvas"></div>

      <header class="topbar">
        <div class="brand">
          <div class="brand-mark">🐟</div>
          <div><strong>KMN AQUA</strong><small>Smart Farm Management</small></div>
        </div>
        <div class="breadcrumb">📍 &nbsp;Farm View <span>›</span> <b id="kmn3d-current-area">Farm Areas</b></div>
        <div class="top-stats">
          <div class="stat">🌴 <b id="kmn3d-area-count">0</b><small>Areas</small></div>
          <div class="stat">▦ <b id="kmn3d-count">0</b><small>Ponds</small></div>
          <div class="stat">📅 <b id="kmn3d-today">Today</b><small>Farm visit</small></div>
        </div>
      </header>

      <aside class="areas-panel">
        <b>Farm Areas</b>
        <div id="kmn3d-area-list"></div>
      </aside>

      <div class="road-hints" aria-hidden="true">
        <span>⌃</span><span>⌃</span><span>⌃</span><span>⌃</span>
      </div>

      <div class="minimap">
        <div class="north">N</div>
        <div class="mini-road"></div>
        <div class="mini-ponds">
          <i></i><i></i><i></i><i></i><i></i><i></i>
        </div>
        <div class="mini-arrow">▲</div>
      </div>

      <aside id="kmn3d-info" class="pond-panel">
        <div class="pond-panel-head">
          <div><small>SELECTED POND</small><h2 id="kmn3d-title">Pond</h2></div>
          <span id="kmn3d-species-badge" class="species-badge">M</span>
        </div>
        <div class="pond-panel-body">
          <div class="status-row">
            <span id="kmn3d-status" class="status-pill">● Running</span>
            <small id="kmn3d-started">Farm record</small>
          </div>
          <div class="doc-block"><strong id="kmn3d-doc">—</strong><b>DOC Today</b></div>
          <div class="metric-line"><span>Expected Harvest</span><strong id="kmn3d-expected">— KG</strong></div>
          <div class="survival">
            <div><span>Survival Rate</span><b id="kmn3d-survival">—</b></div>
            <div class="progress"><i id="kmn3d-survival-bar"></i></div>
          </div>
          <div class="metric-grid">
            <div><small>▤ &nbsp;Density</small><b id="kmn3d-density">—</b></div>
            <div><small>▦ &nbsp;L.V.D</small><b id="kmn3d-date">—</b></div>
            <div><small>♨ &nbsp;Feed/Day</small><b id="kmn3d-feed">—</b></div>
            <div><small>⚖ &nbsp;ABW</small><b id="kmn3d-abw">—</b></div>
          </div>
          <button id="kmn3d-details" class="details-btn">♧ &nbsp; View Details</button>
        </div>
      </aside>

      <nav class="walk-controls">
        <button class="kmn3d-move" data-move="forward"><span>⬆</span><small>Forward</small></button>
        <button class="kmn3d-move" data-move="left"><span>⬅</span><small>Left</small></button>
        <button class="kmn3d-move" data-move="back"><span>⬇</span><small>Back</small></button>
        <button class="kmn3d-move" data-move="right"><span>➡</span><small>Right</small></button>
        <button id="kmn3d-walk-toggle"><span>🚶</span><small>Walk</small></button>
      </nav>
      <div class="help-tip">WASD / arrow keys to move · Drag to look around · Select a pond to visit</div>
    </div>

    <style>
      #kmn3d-wrap{height:690px;width:100%;position:relative;overflow:hidden;border-radius:18px;background:#85cfff;font-family:Arial,sans-serif;color:#fff;isolation:isolate}
      #kmn3d-canvas{position:absolute;inset:0}
      #kmn3d-canvas canvas{display:block;width:100%;height:100%;cursor:grab}
      .topbar{position:absolute;z-index:5;left:0;right:0;top:0;height:78px;display:flex;align-items:center;justify-content:space-between;padding:0 16px;background:linear-gradient(90deg,rgba(7,55,111,.95),rgba(22,117,198,.76) 48%,rgba(22,117,198,.2));gap:12px}
      .brand{height:78px;display:flex;align-items:center;gap:12px;min-width:260px}
      .brand-mark{height:52px;width:52px;border-radius:50%;background:#1685d6;border:3px solid #7bdcff;display:grid;place-items:center;font-size:28px}
      .brand strong{display:block;font-size:24px;letter-spacing:.5px}.brand small{display:block;font-size:12px;margin-top:2px}
      .breadcrumb{border-radius:28px;background:#124f86e8;padding:13px 22px;font-weight:700;white-space:nowrap;box-shadow:0 3px 12px #1234}
      .breadcrumb span{padding:0 13px;color:#9dd9ff}
      .top-stats{display:flex;gap:8px}.stat{min-width:88px;background:#f2f8ffed;color:#16416e;border-radius:16px;padding:8px 12px;display:grid;grid-template-columns:auto auto;column-gap:8px;align-items:center;box-shadow:0 3px 12px #1233;font-size:19px}
      .stat b{font-size:18px}.stat small{grid-column:2;font-size:11px;margin-top:-3px}
      .areas-panel{position:absolute;z-index:5;top:95px;left:14px;width:185px;padding:13px;background:#102f4edb;border:2px solid #9bc9e9;border-radius:15px;box-shadow:0 5px 18px #1235;backdrop-filter:blur(5px)}
      .areas-panel>b{display:block;font-size:17px;margin:0 0 8px 2px}.area-choice{width:100%;border:0;background:transparent;color:#fff;text-align:left;padding:8px 10px;border-radius:10px;font-size:14px;font-weight:700;cursor:pointer;margin:2px 0}
      .area-choice.active{background:#2388e8}.area-dot{display:inline-block;width:13px;height:13px;border-radius:50%;margin-right:9px;vertical-align:middle}
      .pond-panel{position:absolute;z-index:6;right:14px;top:145px;width:285px;max-width:34%;background:#eaf3ff;color:#173a65;border:4px solid #1265c4;border-radius:22px;overflow:hidden;box-shadow:0 7px 24px #1237}
      .pond-panel-head{background:#073e7d;color:white;padding:13px 16px;display:flex;align-items:center;justify-content:space-between}.pond-panel-head small{font-size:9px;opacity:.7;letter-spacing:1px}.pond-panel-head h2{font-size:22px;margin:2px 0 0}.species-badge{background:#1976ed;border-radius:9px;padding:7px 13px;font-size:22px;font-weight:900}
      .pond-panel-body{padding:11px 12px}.status-row{display:flex;justify-content:space-between;align-items:center;gap:6px}.status-row small{font-size:10px;color:#34516e}.status-pill{background:#0cad50;color:white;padding:7px 12px;border-radius:22px;font-size:12px;font-weight:800}
      .doc-block{text-align:center;padding:10px 0 8px;border-bottom:1px solid #b7cde3}.doc-block strong{display:block;font-size:38px;color:#1264d9}.doc-block b{font-size:14px}
      .metric-line{padding:9px 3px;border-bottom:1px solid #b7cde3}.metric-line span{display:block;font-size:12px;font-weight:700}.metric-line strong{display:block;font-size:23px;margin-top:2px}
      .survival{padding:9px 3px}.survival>div:first-child{display:flex;justify-content:space-between;font-weight:700;font-size:13px}.survival b{color:#168344;font-size:19px}.progress{height:10px;background:#c5d5e6;border-radius:20px;margin-top:5px;overflow:hidden}.progress i{display:block;height:100%;width:0;background:#176ed1;border-radius:20px}
      .metric-grid{display:grid;grid-template-columns:1fr 1fr;gap:6px}.metric-grid>div{background:#f5f9ff;border:1px solid #d7e5f5;border-radius:10px;padding:8px}.metric-grid small{display:block;font-size:10px;font-weight:700}.metric-grid b{display:block;font-size:13px;margin:3px 0 0 17px;overflow-wrap:anywhere}
      .details-btn{width:100%;border:0;border-radius:11px;background:#1766ed;color:#fff;font-size:14px;font-weight:800;padding:12px;margin-top:9px;cursor:pointer}
      .walk-controls{position:absolute;z-index:5;bottom:14px;left:50%;transform:translateX(-50%);display:flex;gap:0;background:#303747df;border:1px solid #ffffff40;border-radius:20px;padding:7px 10px;box-shadow:0 5px 20px #1235}
      .walk-controls button{width:72px;border:0;border-right:1px solid #ffffff20;background:transparent;color:#fff;display:flex;flex-direction:column;align-items:center;gap:1px;cursor:pointer}
      .walk-controls button:last-child{border:0}.walk-controls button span{width:48px;height:48px;border-radius:50%;background:#657187;display:grid;place-items:center;font-size:28px;font-weight:bold}.walk-controls button small{font-size:11px;font-weight:700}
      .walk-controls button:active span{background:#1885ef}.help-tip{position:absolute;z-index:5;bottom:16px;left:14px;background:#153d65c9;padding:8px 11px;border-radius:10px;font-size:10px}
      .road-hints{position:absolute;z-index:3;left:50%;top:43%;transform:translate(-50%,-50%);display:flex;flex-direction:column;gap:0;color:#62eaff;text-shadow:0 0 10px #00bfff;font-size:45px;font-weight:900;pointer-events:none;opacity:.9}
      .minimap{position:absolute;z-index:5;left:14px;bottom:14px;width:155px;height:155px;border:5px solid #eaf7ff;border-radius:50%;background:radial-gradient(circle,#287d61,#135b4a);box-shadow:0 4px 18px #1238;overflow:hidden}
      .north{position:absolute;top:4px;left:calc(50% - 13px);z-index:2;background:#174b75;border-radius:50%;width:26px;height:26px;text-align:center;line-height:26px;font-weight:800}
      .mini-road{position:absolute;left:46%;top:0;width:12%;height:100%;background:#d5b17c;border-left:3px solid #92734f;border-right:3px solid #92734f}
      .mini-ponds{position:absolute;inset:35px 10px 14px;display:grid;grid-template-columns:1fr 1fr;gap:5px}.mini-ponds i{background:#419bd0;border:3px solid #c8a36c;border-radius:5px}
      .mini-arrow{position:absolute;bottom:4px;left:calc(50% - 15px);color:#8af0ff;font-size:30px;text-shadow:0 0 5px #0078ff}
      @media(max-width:850px){#kmn3d-wrap{height:650px}.brand{min-width:0}.brand strong{font-size:17px}.brand small{font-size:9px}.breadcrumb{display:none}.top-stats .stat{min-width:55px;padding:6px;font-size:14px}.areas-panel{top:84px;width:130px}.pond-panel{top:205px;width:220px;max-width:48%}.minimap{width:105px;height:105px}.walk-controls button{width:53px}.walk-controls button span{width:38px;height:38px;font-size:22px}.help-tip{display:none}}
      @media(max-width:520px){.topbar{height:65px;padding:0 8px}.brand-mark{width:40px;height:40px}.brand strong{font-size:14px}.top-stats .stat{min-width:42px;grid-template-columns:1fr;text-align:center}.top-stats .stat small{grid-column:1}.areas-panel{width:105px;padding:7px;top:72px}.areas-panel>b{font-size:13px}.area-choice{font-size:11px;padding:6px 3px}.pond-panel{width:190px;max-width:55%;top:165px}.pond-panel-head h2{font-size:17px}.metric-grid b{font-size:11px}.walk-controls{bottom:8px}.walk-controls button{width:43px}.walk-controls button span{width:33px;height:33px;font-size:18px}.walk-controls button small{font-size:9px}.minimap{width:80px;height:80px;left:8px;bottom:8px}.road-hints{font-size:30px}}
    </style>
    <script type="module">
    import * as THREE from "https://cdn.jsdelivr.net/npm/three@0.160.0/build/three.module.js";

    const ponds = __KMN_PONDS__;
    const host = document.getElementById("kmn3d-canvas");
    const wrap = document.getElementById("kmn3d-wrap");
    const areas = [...new Set(ponds.map(p => p.area))];

    document.getElementById("kmn3d-count").textContent = ponds.length;
    document.getElementById("kmn3d-area-count").textContent = areas.length;
    document.getElementById("kmn3d-today").textContent = new Date().toLocaleDateString();

    const scene = new THREE.Scene();
    scene.background = new THREE.Color(0x9bcff0);
    scene.fog = new THREE.Fog(0x9bcff0, 95, 245);

    const camera = new THREE.PerspectiveCamera(58, host.clientWidth / host.clientHeight, 0.1, 500);
    camera.position.set(0, 3.2, 20);
    camera.rotation.order = "YXZ";

    const renderer = new THREE.WebGLRenderer({ antialias: true, powerPreference: "high-performance" });
    renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, 1.7));
    renderer.setSize(host.clientWidth, host.clientHeight);
    renderer.shadowMap.enabled = true;
    renderer.shadowMap.type = THREE.PCFSoftShadowMap;
    renderer.outputColorSpace = THREE.SRGBColorSpace;
    renderer.toneMapping = THREE.ACESFilmicToneMapping;
    renderer.toneMappingExposure = 1.18;
    host.appendChild(renderer.domElement);

    // Natural daylight, soft sky illumination and warm sunlight.
    scene.add(new THREE.HemisphereLight(0xe7f6ff, 0x63734a, 2.0));
    const sun = new THREE.DirectionalLight(0xfff0d8, 3.0);
    sun.position.set(-42, 62, 30);
    sun.castShadow = true;
    sun.shadow.mapSize.set(2048, 2048);
    sun.shadow.camera.left = -90;
    sun.shadow.camera.right = 90;
    sun.shadow.camera.top = 90;
    sun.shadow.camera.bottom = -190;
    sun.shadow.normalBias = 0.025;
    sun.shadow.bias = -0.00015;
    scene.add(sun);

    const mat = (color, roughness=0.9, extra={}) =>
      new THREE.MeshStandardMaterial({ color, roughness, ...extra });

    // Procedural ground textures avoid extra image dependencies.
    function makeTexture(kind, base, colors, count, repeatX, repeatY) {
      const canvas = document.createElement("canvas");
      canvas.width = canvas.height = 512;
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = base;
      ctx.fillRect(0, 0, 512, 512);
      for (let i=0; i<count; i++) {
        const x = Math.random()*512, y = Math.random()*512;
        ctx.globalAlpha = kind === "grass" ? 0.22 : 0.18;
        ctx.fillStyle = colors[i % colors.length];
        if (kind === "grass") {
          ctx.lineWidth = 1 + Math.random();
          ctx.beginPath();
          ctx.moveTo(x,y);
          ctx.lineTo(x+(Math.random()-.5)*5,y-2-Math.random()*8);
          ctx.strokeStyle = ctx.fillStyle;
          ctx.stroke();
        } else {
          const r = 1 + Math.random()*3;
          ctx.beginPath();
          ctx.ellipse(x,y,r,r*.6,Math.random(),0,Math.PI*2);
          ctx.fill();
        }
      }
      ctx.globalAlpha = 1;
      const texture = new THREE.CanvasTexture(canvas);
      texture.wrapS = texture.wrapT = THREE.RepeatWrapping;
      texture.repeat.set(repeatX, repeatY);
      texture.colorSpace = THREE.SRGBColorSpace;
      texture.anisotropy = renderer.capabilities.getMaxAnisotropy();
      return texture;
    }

    const grassTexture = makeTexture("grass", "#638e43",
      ["#315f31","#80a951","#a4b96b","#527a39"], 18000, 18, 22);
    const dirtTexture = makeTexture("dirt", "#b98c5e",
      ["#876442","#d0a574","#e0bd8c","#9d754d"], 11000, 2, 30);
    const soilTexture = makeTexture("soil", "#92704c",
      ["#6d5038","#b38b5c","#c29b6b","#806044"], 9000, 3, 3);

    const ground = new THREE.Mesh(
      new THREE.PlaneGeometry(300, 420),
      new THREE.MeshStandardMaterial({ map: grassTexture, roughness: 1 })
    );
    ground.rotation.x = -Math.PI/2;
    ground.position.set(0, -0.18, -115);
    ground.receiveShadow = true;
    scene.add(ground);

    // Main compacted-earth farm road, with natural shoulders and wheel tracks.
    const road = new THREE.Mesh(
      new THREE.PlaneGeometry(10.5, 390),
      new THREE.MeshStandardMaterial({ map: dirtTexture, roughness: 1 })
    );
    road.rotation.x = -Math.PI/2;
    road.position.set(0, 0.015, -115);
    road.receiveShadow = true;
    scene.add(road);

    const shoulderMat = mat(0x9c8059);
    for (const side of [-1,1]) {
      const shoulder = new THREE.Mesh(new THREE.BoxGeometry(1.15,.12,390), shoulderMat);
      shoulder.position.set(side*5.7, -.005, -115);
      shoulder.receiveShadow = true;
      scene.add(shoulder);
      const verge = new THREE.Mesh(new THREE.BoxGeometry(.32,.08,390), mat(0x658a43));
      verge.position.set(side*6.35,.015,-115);
      scene.add(verge);
    }

    // Small gravel and wheel-worn details on the road.
    const gravelMat = [mat(0x9c7951),mat(0xd0aa79),mat(0x795d43)];
    for(let i=0;i<650;i++){
      const x=(Math.random()-.5)*8.8;
      const z=110-Math.random()*390;
      const pebble=new THREE.Mesh(
        new THREE.SphereGeometry(.035+Math.random()*.055,5,4),
        gravelMat[i%gravelMat.length]
      );
      pebble.scale.y=.25;
      pebble.position.set(x,.105,z);
      scene.add(pebble);
    }

    // Low grass mounds, plants and small flowering shrubs along the road.
    function addBush(x,z,scale=1) {
      const group = new THREE.Group();
      const greens=[0x376f32,0x4f8839,0x659b43,0x2f6534];
      for(let i=0;i<5;i++){
        const leaf=new THREE.Mesh(
          new THREE.IcosahedronGeometry(.42+Math.random()*.2,1),
          mat(greens[i%greens.length],1)
        );
        leaf.position.set((Math.random()-.5)*.65,.25+Math.random()*.3,(Math.random()-.5)*.55);
        leaf.scale.set(1.2,.75,1);
        leaf.castShadow=true;
        group.add(leaf);
      }
      for(let i=0;i<3;i++){
        const flower=new THREE.Mesh(new THREE.SphereGeometry(.09,7,6),
          mat([0xffd34e,0xfff0db,0xf28c54][i]));
        flower.position.set((Math.random()-.5)*.7,.62,(Math.random()-.5)*.6);
        group.add(flower);
      }
      group.position.set(x,0,z);
      group.scale.setScalar(scale);
      scene.add(group);
    }

    for(let z=10;z>-210;z-=5.5){
      for(const side of [-1,1]){
        addBush(side*(6.8+Math.random()*1.2),z+(Math.random()-.5)*2,.65+Math.random()*.55);
      }
    }

    // Roadside black-and-yellow safety posts.
    const postMat=mat(0x242b2b), yellowMat=mat(0xffc629);
    for(let z=12;z>-210;z-=8){
      for(const side of [-1,1]){
        const x=side*5.15;
        const post=new THREE.Mesh(new THREE.CylinderGeometry(.13,.16,1.05,10),postMat);
        post.position.set(x,.53,z);
        post.castShadow=true;
        scene.add(post);
        for(let b=0;b<2;b++){
          const band=new THREE.Mesh(new THREE.CylinderGeometry(.135,.135,.17,10),yellowMat);
          band.position.set(x,.35+b*.48,z);
          scene.add(band);
        }
      }
    }

    // Realistic raised pond banks with a sloped profile.
    const pondMeshes=[];
    const pondGroups=[];
    const labelSprites=[];
    const animatedWater=[];

    function makePondLabel(text, color) {
      const c=document.createElement("canvas");
      c.width=512; c.height=170;
      const ctx=c.getContext("2d");
      ctx.fillStyle="rgba(7,35,65,.96)";
      ctx.beginPath(); ctx.roundRect(8,8,496,154,22); ctx.fill();
      ctx.fillStyle=color;
      ctx.beginPath(); ctx.roundRect(18,18,476,134,17); ctx.fill();
      ctx.strokeStyle="#f4fbff"; ctx.lineWidth=7; ctx.stroke();
      ctx.font="bold 56px Arial"; ctx.textAlign="center"; ctx.fillStyle="#fff";
      ctx.fillText(text,256,84);
      ctx.font="bold 38px Arial";
      ctx.fillText(text.includes("  ") ? "" : "",256,130);
      const texture=new THREE.CanvasTexture(c);
      texture.colorSpace=THREE.SRGBColorSpace;
      const sprite=new THREE.Sprite(new THREE.SpriteMaterial({map:texture,transparent:true,depthTest:true}));
      sprite.scale.set(5.4,1.8,1);
      return sprite;
    }

    function addBankSide(group, x1,z1,x2,z2, inner1,inner2, color) {
      const geometry=new THREE.BufferGeometry();
      const positions=new Float32Array([
        x1,.35,z1, x2,.35,z2,
        inner2,.70,z2+(z2-z1)*0, inner1,.70,z1
      ]);
      // The pond banks are built as four separate sloped strips.
      geometry.setAttribute("position",new THREE.BufferAttribute(positions,3));
      geometry.setIndex([0,1,2,0,2,3]);
      geometry.computeVertexNormals();
      const bank=new THREE.Mesh(geometry,new THREE.MeshStandardMaterial({
        map:soilTexture,color,roughness:1,side:THREE.DoubleSide
      }));
      bank.castShadow=true; bank.receiveShadow=true; group.add(bank);
    }

    function makePond(p,x,z) {
      const group=new THREE.Group();
      group.position.set(x,0,z);
      scene.add(group);
      pondGroups.push(group);

      const outerW=15.2, outerD=11.4, waterW=12.6, waterD=8.8;
      const outerX=outerW/2, outerZ=outerD/2;
      const innerX=waterW/2, innerZ=waterD/2;

      // Broad grass-covered perimeter platform.
      const platform=new THREE.Mesh(
        new THREE.BoxGeometry(outerW,.42,outerD),
        mat(0x668d48,1)
      );
      platform.position.y=.17;
      platform.receiveShadow=true;
      platform.castShadow=true;
      group.add(platform);

      // Earth core beneath the embankment.
      const earth=new THREE.Mesh(
        new THREE.BoxGeometry(outerW-.5,.42,outerD-.5),
        new THREE.MeshStandardMaterial({map:soilTexture,roughness:1})
      );
      earth.position.y=.47;
      earth.receiveShadow=true;
      group.add(earth);

      // Four sloped bank faces, with an exposed compacted-earth inner wall.
      const bankMat=new THREE.MeshStandardMaterial({map:soilTexture,color:0xb38a5b,roughness:1,side:THREE.DoubleSide});
      function bankStrip(points) {
        const geo=new THREE.BufferGeometry();
        geo.setAttribute("position",new THREE.Float32BufferAttribute(points,3));
        geo.setIndex([0,1,2,0,2,3]);
        geo.computeVertexNormals();
        const mesh=new THREE.Mesh(geo,bankMat);
        mesh.castShadow=true; mesh.receiveShadow=true; group.add(mesh);
      }
      const topY=.88, waterY=.66;
      bankStrip([-outerX,topY,-outerZ, outerX,topY,-outerZ, innerX,waterY,-innerZ, -innerX,waterY,-innerZ]);
      bankStrip([outerX,topY,outerZ, -outerX,topY,outerZ, -innerX,waterY,innerZ, innerX,waterY,innerZ]);
      bankStrip([-outerX,topY,outerZ, -outerX,topY,-outerZ, -innerX,waterY,-innerZ, -innerX,waterY,innerZ]);
      bankStrip([outerX,topY,-outerZ, outerX,topY,outerZ, innerX,waterY,innerZ, innerX,waterY,-innerZ]);

      // Green turf cap and narrow sand track around the pond.
      const capMat=mat(0x6f9d4d,1);
      const caps=[
        [outerW,.16,.5,0,.91,-outerZ+.2],
        [outerW,.16,.5,0,.91,outerZ-.2],
        [.5,.16,outerD-.8,-outerX+.2,.91,0],
        [.5,.16,outerD-.8,outerX-.2,.91,0]
      ];
      for(const [w,h,d,px,py,pz] of caps){
        const cap=new THREE.Mesh(new THREE.BoxGeometry(w,h,d),capMat);
        cap.position.set(px,py,pz); cap.castShadow=true; group.add(cap);
      }

      // Shallow, naturally coloured water with a fine animated wave surface.
      const waterGeometry=new THREE.PlaneGeometry(waterW,waterD,48,36);
      const waterMaterial=new THREE.MeshPhysicalMaterial({
        color:0x4a9ebc,roughness:.19,metalness:.08,
        clearcoat:1,clearcoatRoughness:.1,
        transparent:true,opacity:.94,
        side:THREE.DoubleSide
      });
      const water=new THREE.Mesh(waterGeometry,waterMaterial);
      water.rotation.x=-Math.PI/2;
      water.position.set(0,.685,0);
      water.userData.wave=true;
      water.userData.basePositions=waterGeometry.attributes.position.array.slice();
      water.userData.pond=p;
      water.receiveShadow=true;
      group.add(water);
      pondMeshes.push(water);
      animatedWater.push(water);

      // Slightly irregular shoreline and thin wet-earth strip.
      const shoreline=mat(0x806347,1);
      for(const side of [-1,1]){
        const edge=new THREE.Mesh(new THREE.BoxGeometry(waterW+.28,.07,.22),shoreline);
        edge.position.set(0,.68,side*(innerZ+.08));
        group.add(edge);
        const edge2=new THREE.Mesh(new THREE.BoxGeometry(.22,.07,waterD),shoreline);
        edge2.position.set(side*(innerX+.08),.68,0);
        group.add(edge2);
      }

      // Floating aerator platform and motor.
      const fx=x<0?1.9:-1.9, fz=-.25;
      const float=new THREE.Mesh(new THREE.CylinderGeometry(.58,.68,.16,24),mat(0xd9e2dc,.5));
      float.position.set(fx,.78,fz); group.add(float);
      const ring=new THREE.Mesh(new THREE.TorusGeometry(.55,.075,10,28),mat(0xf4f4e8,.35));
      ring.rotation.x=Math.PI/2; ring.position.set(fx,.86,fz); group.add(ring);
      const motor=new THREE.Mesh(new THREE.CylinderGeometry(.2,.25,.36,16),mat(0x344c55,.5));
      motor.position.set(fx,.99,fz); motor.castShadow=true; group.add(motor);
      const motorTop=new THREE.Mesh(new THREE.CylinderGeometry(.14,.18,.08,16),mat(0x1e3038,.45));
      motorTop.position.set(fx,1.21,fz); group.add(motorTop);

      // Fan-shaped spray, droplets and expanding water rings.
      const sprayDrops=[];
      for(let i=0;i<22;i++){
        const drop=new THREE.Mesh(
          new THREE.SphereGeometry(.045+Math.random()*.035,7,6),
          new THREE.MeshBasicMaterial({color:0xe9fbff,transparent:true,opacity:.85})
        );
        drop.userData={spray:true,phase:i/22*Math.PI*2,fx,fz};
        group.add(drop); sprayDrops.push(drop);
      }
      const rippleRings=[];
      for(let i=0;i<4;i++){
        const ripple=new THREE.Mesh(
          new THREE.RingGeometry(.2,.27,32),
          new THREE.MeshBasicMaterial({color:0xd8f5ff,transparent:true,opacity:.35,side:THREE.DoubleSide})
        );
        ripple.rotation.x=-Math.PI/2;
        ripple.position.set(fx+(i%2)*.7-.35,.704,fz+Math.floor(i/2)*.55-.25);
        ripple.userData={ripple:true,phase:i*.7};
        group.add(ripple); rippleRings.push(ripple);
      }

      // Road-side access ramp, pond number board and posts.
      const ramp=new THREE.Mesh(new THREE.BoxGeometry(2.8,.16,3.6),mat(0xb18b5d));
      ramp.position.set(x<0?outerX-.1:-outerX+.1,.91,1.5);
      group.add(ramp);
      const signX=x<0?outerX-.7:-outerX+.7;
      const sign=makePondLabel("POND "+p.pond,p.letter==="M"?"#1769d2":(p.letter==="V"?"#079b68":"#456d8d"));
      sign.position.set(signX,2.45,-outerZ-.2);
      group.add(sign); labelSprites.push(sign);
      for(let i=0;i<2;i++){
        const pole=new THREE.Mesh(new THREE.CylinderGeometry(.07,.09,1.65,9),mat(0x414b49));
        pole.position.set(signX+(i?1.5:-1.5),1.05,-outerZ-.2);
        pole.castShadow=true; group.add(pole);
      }

      // Flowering shrubs on the berm.
      for(let i=0;i<7;i++){
        addBush(x<0?x+7.4:x-7.4,z-4.3+i*1.35,.58);
      }

      group.userData.pond=p;
    }

    // Place each area's ponds in paired rows along the main farm road.
    const pondGap=18.5;
    let roadCursor=3;
    areas.forEach(area=>{
      const areaPonds=ponds.filter(p=>p.area===area);
      areaPonds.forEach((p,j)=>{
        const row=Math.floor(j/2);
        const side=j%2===0?-1:1;
        makePond(p,side*14.1,roadCursor-row*pondGap);
      });
      roadCursor-=Math.max(Math.ceil(areaPonds.length/2),1)*pondGap+10;
    });

    // Tropical palms: curved-looking segmented trunks and broad leaf fronds.
    function makePalm(x,z,height=7) {
      const trunkMat=mat(0x8c6038,1);
      const trunk=new THREE.Mesh(new THREE.CylinderGeometry(.18,.34,height,10),trunkMat);
      trunk.position.set(x,height/2,z);
      trunk.rotation.z=(Math.random()-.5)*.08;
      trunk.castShadow=true; scene.add(trunk);

      for(let y=1;y<height-0.5;y+=.75){
        const ring=new THREE.Mesh(new THREE.TorusGeometry(.23*(1-y/height*.45),.035,5,12),mat(0x69492e));
        ring.rotation.x=Math.PI/2;
        ring.position.set(x,y,z);
        scene.add(ring);
      }

      const crownY=height-.05;
      const crown=new THREE.Mesh(new THREE.SphereGeometry(.38,10,8),mat(0x6d8b3b));
      crown.position.set(x,crownY,z); scene.add(crown);

      for(let f=0;f<11;f++){
        const angle=f/11*Math.PI*2;
        const length=2.1+(f%3)*.28;
        const leafGroup=new THREE.Group();
        const stem=new THREE.Mesh(new THREE.CylinderGeometry(.035,.055,length,6),mat(0x6e8b3e));
        stem.rotation.z=Math.PI/2;
        stem.position.x=length*.5;
        leafGroup.add(stem);
        for(let k=1;k<=8;k++){
          const t=k/9;
          const leaflet=new THREE.Mesh(
            new THREE.ConeGeometry(.12,.72,5),
            mat(k%2?0x27733a:0x398b45,1)
          );
          leaflet.position.set(length*t,-.12-Math.sin(t*Math.PI)*.22,0);
          leaflet.rotation.z=-Math.PI/2;
          leaflet.scale.set(.75,1,1);
          leafGroup.add(leaflet);
        }
        leafGroup.position.set(x,crownY,z);
        leafGroup.rotation.y=angle;
        leafGroup.rotation.z=-.35;
        leafGroup.castShadow=true;
        scene.add(leafGroup);
      }
    }

    for(let i=0;i<52;i++){
      const side=i%2===0?-1:1;
      const z=18-Math.floor(i/2)*6.8;
      makePalm(side*(24+Math.random()*12),z,5.8+Math.random()*2.3);
    }

    // Distant tree line gives the farm a real sense of scale and depth.
    for(let i=0;i<90;i++){
      const x=(Math.random()-.5)*170;
      if(Math.abs(x)<19) continue;
      const z=-105-Math.random()*90;
      const h=3.5+Math.random()*3.5;
      const trunk=new THREE.Mesh(new THREE.CylinderGeometry(.12,.22,h,7),mat(0x765337));
      trunk.position.set(x,h/2,z); scene.add(trunk);
      const crown=new THREE.Mesh(new THREE.SphereGeometry(1.5+Math.random(),9,7),
        mat([0x286b37,0x397e3e,0x4b8b43][i%3],1));
      crown.position.set(x,h+.7,z);
      crown.scale.y=.8; crown.castShadow=true; scene.add(crown);
    }

    // Simple farm building at the far end of the access road.
    const building=new THREE.Group();
    const walls=new THREE.Mesh(new THREE.BoxGeometry(13,3.3,7),mat(0xe4d7bd,.95));
    walls.position.y=1.7; walls.castShadow=true; walls.receiveShadow=true; building.add(walls);
    const roof=new THREE.Mesh(new THREE.ConeGeometry(8.6,2.5,4),mat(0x9f4b35,.8));
    roof.rotation.y=Math.PI/4; roof.position.y=4.45; roof.scale.z=.72; roof.castShadow=true; building.add(roof);
    for(let i=0;i<4;i++){
      const window=new THREE.Mesh(new THREE.BoxGeometry(1.15,1.1,.08),mat(0x5b9bb0,.35,{metalness:.1}));
      window.position.set(-4.5+i*3,2.0,3.56); building.add(window);
    }
    building.position.set(0,0,-125);
    scene.add(building);

    // Farm area selector.
    const areaList=document.getElementById("kmn3d-area-list");
    const areaColors=["#2688ef","#16bd65","#f0a51c","#b84de8","#e45b58","#16a6b5"];
    areas.forEach((area,i)=>{
      const button=document.createElement("button");
      button.className="area-choice"+(i===0?" active":"");
      button.innerHTML='<span class="area-dot" style="background:'+areaColors[i%areaColors.length]+'"></span>'+area;
      button.addEventListener("click",()=>{
        document.querySelectorAll("#kmn3d-wrap .area-choice").forEach(el=>el.classList.remove("active"));
        button.classList.add("active");
        document.getElementById("kmn3d-current-area").textContent=area;
        const target=ponds.find(p=>p.area===area);
        const group=pondGroups.find(g=>g.userData.pond===target);
        if(group){
          camera.position.set(0,3.2,group.position.z+18);
          yaw=0; pitch=-.08;
          showPond(target);
        }
      });
      areaList.appendChild(button);
    });

    let yaw=0,pitch=-.08;
    const moving={forward:false,back:false,left:false,right:false};
    const keys={};
    let autoWalk=false,dragging=false,lastX=0,lastY=0;

    function showPond(p){
      const safe=v=>String(v??"—").replace(/[&<>"']/g,ch=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));
      document.getElementById("kmn3d-info").style.display="block";
      document.getElementById("kmn3d-title").textContent="Pond "+p.pond;
      const badge=document.getElementById("kmn3d-species-badge");
      badge.textContent=p.letter||"?";
      badge.style.background=p.letter==="V"?"#079c64":"#1976ed";
      badge.title=p.species||"";
      const status=document.getElementById("kmn3d-status");
      status.textContent="● "+p.status;
      status.style.background=p.status==="Running"?"#0cad50":(p.status==="Partial H"?"#e5a400":"#69798b");
      document.getElementById("kmn3d-started").textContent="L.V.D: "+safe(p.date);
      document.getElementById("kmn3d-doc").textContent=safe(p.doc);
      document.getElementById("kmn3d-expected").textContent=safe(p.expected)+" KG";
      document.getElementById("kmn3d-survival").textContent=safe(p.survival);
      const survival=parseFloat(String(p.survival).replace("%",""));
      document.getElementById("kmn3d-survival-bar").style.width=
        (Number.isFinite(survival)?Math.max(0,Math.min(100,survival)):0)+"%";
      document.getElementById("kmn3d-density").textContent=safe(p.density);
      document.getElementById("kmn3d-date").textContent=safe(p.date);
      document.getElementById("kmn3d-feed").textContent=safe(p.feed);
      document.getElementById("kmn3d-abw").textContent=safe(p.abw);
      document.getElementById("kmn3d-current-area").textContent=p.area;
    }

    // Click a water surface to select its pond.
    const raycaster=new THREE.Raycaster();
    const pointer=new THREE.Vector2();
    renderer.domElement.addEventListener("click",e=>{
      if(dragging) return;
      const rect=renderer.domElement.getBoundingClientRect();
      pointer.x=((e.clientX-rect.left)/rect.width)*2-1;
      pointer.y=-((e.clientY-rect.top)/rect.height)*2+1;
      raycaster.setFromCamera(pointer,camera);
      const hit=raycaster.intersectObjects(pondMeshes)[0];
      if(hit){showPond(hit.object.userData.pond);autoWalk=false;}
    });

    renderer.domElement.addEventListener("pointerdown",e=>{
      dragging=true;lastX=e.clientX;lastY=e.clientY;
      renderer.domElement.setPointerCapture(e.pointerId);
    });
    renderer.domElement.addEventListener("pointermove",e=>{
      if(!dragging) return;
      yaw-=(e.clientX-lastX)*.0035;
      pitch=Math.max(-.65,Math.min(.42,pitch-(e.clientY-lastY)*.0025));
      lastX=e.clientX;lastY=e.clientY;
    });
    renderer.domElement.addEventListener("pointerup",()=>dragging=false);
    renderer.domElement.addEventListener("pointercancel",()=>dragging=false);

    window.addEventListener("keydown",e=>{
      const key=e.key.toLowerCase();
      keys[key]=true;
      if(["arrowup","arrowdown","arrowleft","arrowright"," "].includes(key)) e.preventDefault();
    });
    window.addEventListener("keyup",e=>keys[e.key.toLowerCase()]=false);
    document.querySelectorAll("#kmn3d-wrap .kmn3d-move").forEach(button=>{
      const direction=button.dataset.move;
      button.addEventListener("pointerdown",e=>{e.preventDefault();moving[direction]=true;});
      ["pointerup","pointerleave","pointercancel"].forEach(eventName=>
        button.addEventListener(eventName,()=>moving[direction]=false)
      );
    });
    document.getElementById("kmn3d-walk-toggle").addEventListener("click",()=>{
      autoWalk=!autoWalk;
      document.querySelector("#kmn3d-walk-toggle small").textContent=autoWalk?"Stop":"Walk";
    });
    document.getElementById("kmn3d-details").addEventListener("click",()=>{
      const pond=ponds.find(p=>p.pond===document.getElementById("kmn3d-title").textContent.replace("Pond ",""));
      if(pond) showPond(pond);
    });

    if(ponds.length) showPond(ponds[0]);

    const clock=new THREE.Clock();
    const forwardDir=new THREE.Vector3();
    const sideDir=new THREE.Vector3();

    function animate(){
      requestAnimationFrame(animate);
      const dt=Math.min(clock.getDelta(),.05);
      const t=clock.elapsedTime;

      const forward=(keys.w||keys.arrowup||moving.forward||autoWalk)?1:0;
      const back=(keys.s||keys.arrowdown||moving.back)?1:0;
      const left=(keys.a||keys.arrowleft||moving.left)?1:0;
      const right=(keys.d||keys.arrowright||moving.right)?1:0;
      const movingNow=forward+back+left+right>0;
      const speed=7.2*dt;

      forwardDir.set(-Math.sin(yaw),0,-Math.cos(yaw));
      sideDir.set(Math.cos(yaw),0,-Math.sin(yaw));
      camera.position.addScaledVector(forwardDir,(forward-back)*speed);
      camera.position.addScaledVector(sideDir,(right-left)*speed);
      camera.position.x=THREE.MathUtils.clamp(camera.position.x,-32,32);
      camera.position.z=THREE.MathUtils.clamp(camera.position.z,-285,22);
      camera.position.y=3.15+(movingNow?Math.sin(t*7)*.025:0);

      camera.rotation.y=yaw;
      camera.rotation.x=pitch;

      // Animate water vertices for subtle wind-driven movement.
      animatedWater.forEach(water=>{
        const attr=water.geometry.attributes.position;
        const base=water.userData.basePositions;
        for(let i=0;i<attr.count;i++){
          const x=base[i*3], y=base[i*3+1];
          attr.setZ(i,
            Math.sin(x*1.25+t*1.05)*.025+
            Math.cos(y*1.7+t*.8)*.018+
            Math.sin((x+y)*.7+t*.55)*.012
          );
        }
        attr.needsUpdate=true;
        water.geometry.computeVertexNormals();
      });

      // Aerator droplets and expanding circular ripples.
      scene.traverse(object=>{
        if(object.userData.spray){
          const d=object.userData;
          const phase=(t*1.7+d.phase)%(Math.PI*2);
          object.position.set(
            d.fx+Math.cos(phase)*(.34+Math.sin(phase)*.24),
            1.25+Math.abs(Math.sin(phase))*1.0,
            d.fz+Math.sin(phase)*(.34+Math.sin(phase)*.24)
          );
        }
        if(object.userData.ripple){
          const phase=(t*.55+object.userData.phase)%(Math.PI*2);
          const scale=.55+(phase/(Math.PI*2))*1.8;
          object.scale.setScalar(scale);
          object.material.opacity=.28*(1-phase/(Math.PI*2));
        }
      });

      renderer.render(scene,camera);
    }

    animate();
    const resize=()=>{
      const width=host.clientWidth,height=host.clientHeight;
      if(!width||!height) return;
      camera.aspect=width/height;
      camera.updateProjectionMatrix();
      renderer.setSize(width,height);
    };
    new ResizeObserver(resize).observe(host);
    </script>
    </div>
    """
    _walk_html = _walk_html.replace("__KMN_PONDS__", _walk_payload)
    components.html(_walk_html, height=710, scrolling=False)

# =========================================================================
# SALES DETAILS — read-only, straight from the Sales Details Google Sheet,
# filtered to the Customer Code belonging to the Customer + Farm selected
# above. VIEW-ONLY: there is no delete/recycle-bin control here — a date
# already marked Settle = 'Yes' in the Sheet (e.g. by the full manager
# app) stays excluded, but nothing on this page can set that flag itself.
# =========================================================================
st.markdown("---")
st.markdown(f"#### 🧾 Sales Details — {farm}")

try:
    df_sales = load_sales_data()
except Exception as e:
    df_sales = None
    st.error(f"❌ Could not connect to the Sales Details Google Sheet. Check sharing settings.\n\n{e}")

if df_sales is not None:
    if not selected_customer_code:
        st.info(
            "No Customer Code found for this farm in 'Customer List.xlsx', so Sales Details "
            "can't be filtered. Add a 'Customer Code' column to the customer list to enable this."
        )
    elif len(df_sales) == 0:
        st.info("No sales records found in the Sales Details sheet.")
    else:
        df_sales_farm = df_sales[
            df_sales["Customer Code"].astype(str).str.strip().str.lower()
            == selected_customer_code.strip().lower()
        ].copy()

        if len(df_sales_farm) == 0:
            st.info(f"No sales records found for Customer Code '{selected_customer_code}'.")
        else:
            df_sales_farm["Quantity"] = pd.to_numeric(df_sales_farm["Quantity"], errors="coerce").fillna(0)
            df_sales_farm["Sales Amt"] = pd.to_numeric(df_sales_farm["Sales Amt"], errors="coerce").fillna(0)
            df_sales_farm["Settle"] = df_sales_farm["Settle"].astype(str)

            # Same pivot as before: one row per Date, one column per Item
            # Description, cell value = summed Quantity for that date/item.
            pivot_sales = df_sales_farm.pivot_table(
                index="Date",
                columns="Item Description",
                values="Quantity",
                aggfunc="sum",
                fill_value=0,
            )
            pivot_sales = pivot_sales.sort_index()
            pivot_sales.index.name = "Date"

            # Dates already marked Settle = 'Yes' in the Sheet are treated
            # as permanently removed — they're excluded before the table
            # is even built, so a refresh doesn't bring them back.
            _settled_by_date = (
                df_sales_farm.groupby("Date")["Settle"]
                .apply(lambda s: s.str.strip().str.lower().eq("yes").all())
            )

            pivot_display = pivot_sales.reset_index()
            pivot_display = pivot_display[
                ~pivot_display["Date"].map(_settled_by_date).fillna(False)
            ].reset_index(drop=True)

            # VIEW-ONLY: no recycle-bin / delete control here — Technical
            # Officers & Marketing Managers can only view these sales line
            # items, never remove one. A date already marked Settle = 'Yes'
            # in the Sheet (e.g. by the full manager app) is still excluded
            # above, but nothing on this page can set that flag itself.
            st.dataframe(
                pivot_display,
                use_container_width=True,
                hide_index=True,
            )

            # Last Feed Order — the most recent date on which any FEED
            # item ("Item No." starting with "FEED", same prefix check
            # used for the Total Quantity/Total Sales Amt figures below)
            # was purchased for this farm, plus the total feed Quantity
            # bought on that date. Uses df_sales_farm (not yet filtered to
            # visible/kept dates) so a settled date's last feed order still
            # shows here even if that date's row is excluded from the
            # pivot table above.
            _last_feed_mask = (
                df_sales_farm["Item No."].astype(str).str.strip().str.upper().str.startswith("FEED")
            )
            df_last_feed = df_sales_farm[_last_feed_mask]
            if len(df_last_feed) > 0:
                _last_feed_date = df_last_feed["Date"].max()
                _last_feed_items = (
                    df_last_feed[df_last_feed["Date"] == _last_feed_date]
                    .groupby("Item Description")["Quantity"]
                    .sum()
                )
                _last_feed_order_str = ", ".join(
                    f"{_item} - {_qty:,.0f}" for _item, _qty in _last_feed_items.items()
                )
                st.markdown(
                    f"**Last Feed Order: {_last_feed_order_str}  |  Last Feed Purchased Date: {_last_feed_date}**"
                )
            else:
                st.markdown("**Last Feed Order: -  |  Last Feed Purchased Date: -**")

            kept_dates = pivot_display["Date"].dropna()

            df_sales_farm_visible = df_sales_farm[df_sales_farm["Date"].isin(kept_dates)]

            _caption = (
                f"{len(df_sales_farm_visible)} sales line item(s) across "
                f"{len(kept_dates)} date(s) for Customer Code '{selected_customer_code}'."
            )
            st.caption(_caption)

            # Total Quantity / Total Sales Amt reflect FEED items only —
            # rows whose "Item No." starts with "FEED" (same prefix check
            # used elsewhere in the family of apps), so non-feed line
            # items no longer inflate these two totals.
            _sales_totals_feed_mask = (
                df_sales_farm_visible["Item No."].astype(str).str.strip().str.upper().str.startswith("FEED")
            )
            df_sales_farm_visible_feed_only = df_sales_farm_visible[_sales_totals_feed_mask]

            total_qty = df_sales_farm_visible_feed_only["Quantity"].sum() if len(df_sales_farm_visible_feed_only) else 0
            total_amt = df_sales_farm_visible_feed_only["Sales Amt"].sum() if len(df_sales_farm_visible_feed_only) else 0
            st.markdown(
                f"**Total Feed Quantity: {total_qty:,.0f}  |  Total Feed Sales Amt: {total_amt:,.2f}**"
            )

            # =================================================================
            # FEED ORDER STATUS — two rows of rectangles, one per feed size,
            # in a fixed order: NANAMI FEED sizes, then EGO FEED sizes. Each
            # box shows that size's total purchased Quantity in the middle
            # and its latest purchase Date below. Boxes are colored one way
            # if any quantity has been purchased, another if not yet.
            #
            # NANAMI_LIMIT_FACTORS / EGO_LIMIT_FACTORS hold the "Do not
            # exceed" formula for each brand's sizes. Each size's limit =
            # factor * that farm's Total Density for the species the brand
            # is fed to — NANAMI uses Vannamei Ponds Total Density, EGO
            # uses Monodon Ponds Total Density. These feed-limit densities
            # come from total_density_for_feed_limit_by_species (computed in
            # "All Saved Records" above), which INCLUDES ponds at Full
            # Harvest, unlike the displayed "Ponds Total Density" lines.
            # =================================================================
            NANAMI_FEED_ORDER = [
                "NANAMI 1", "NANAMI 1S", "NANAMI 2S", "NANAMI 3S",
                "NANAMI 3M", "NANAMI 3L", "NANAMI 4",
            ]
            EGO_FEED_ORDER = [
                "EGO - 01", "EGO - 01S", "EGO - 02S", "EGO - 03S",
                "EGO - 03M", "EGO - 03L", "EGO - 04L",
            ]
            NANAMI_LIMIT_FACTORS = {
                "NANAMI 1": 50 / 100000,
                "NANAMI 1S": 150 / 100000,
                "NANAMI 2S": 150 / 100000,
                "NANAMI 3S": 150 / 100000,
                "NANAMI 3M": 750 / 100000,
                "NANAMI 3L": 1000 / 100000
            }
            EGO_LIMIT_FACTORS = {
                "EGO - 01": 50 / 100000,
                "EGO - 01S": 150 / 100000,
                "EGO - 02S": 150 / 100000,
                "EGO - 03S": 200 / 100000,
                "EGO - 03M": 500 / 100000,
                "EGO - 03L": 750 / 100000, "EGO - 04L": 1000 / 100000
            }

            # The Vannamei / Monodon entries from
            # total_density_for_feed_limit_by_species (computed in the
            # "All Saved Records" section above, for this same Customer +
            # Farm, INCLUDING Full H ponds). Matched case-insensitively
            # since the exact text comes from whatever the Species Culture
            # column contains (e.g. "Vannamei", "L. vannamei", "Monodon",
            # etc.).
            _vannamei_total_density = 0.0
            _monodon_total_density = 0.0
            for _density_species_key, _density_species_val in total_density_for_feed_limit_by_species.items():
                _density_key_lower = str(_density_species_key).lower()
                if "vannamei" in _density_key_lower:
                    _vannamei_total_density = _density_species_val
                elif "monodon" in _density_key_lower:
                    _monodon_total_density = _density_species_val

            def _escape_html_feed(v):
                return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

            def _render_feed_row(title, size_labels, limit_factors=None, limit_density=0.0):
                _desc_upper = df_sales_farm_visible["Item Description"].astype(str).str.strip().str.upper()
                boxes_html = ""
                for _label in size_labels:
                    _subset = df_sales_farm_visible[_desc_upper == _label.upper()]
                    _qty = _subset["Quantity"].sum() if len(_subset) else 0
                    _latest_date = _subset["Date"].max() if len(_subset) else "-"
                    _has_qty = _qty > 0

                    # "Do not exceed" limit for this size, if it has one —
                    # factor * limit_density (Vannamei Ponds Total Density
                    # for NANAMI, Monodon Ponds Total Density for EGO).
                    _limit_val = None
                    if limit_factors and _label in limit_factors:
                        _limit_val = limit_factors[_label] * limit_density

                    if _limit_val is not None and _qty > _limit_val:
                        _box_color = "#ff4d4d"  # red — exceeded its "Do not exceed" limit
                    elif _has_qty:
                        _box_color = "#d4edda"  # green if purchased, gray if not yet
                    else:
                        _box_color = "#e2e2e2"

                    _qty_label = f"{_qty:,.0f}" if _has_qty else "-"

                    # Limit caption sits BELOW the box, outside its border —
                    # only shown for sizes that have a limit_factors entry.
                    _limit_caption_html = ""
                    if _limit_val is not None:
                        _limit_caption_html = (
                            "<div style='font-size:0.65rem;color:#555;text-align:center;"
                            f"margin-top:3px;max-width:120px;'>Do not exceed: {_limit_val:,.2f}</div>"
                        )

                    boxes_html += (
                        "<div style='display:flex;flex-direction:column;align-items:center;margin:5px;'>"
                        "<div style='width:120px;height:80px;border:2px solid #333;border-radius:6px;"
                        "display:flex;flex-direction:column;align-items:center;justify-content:center;"
                        f"background:{_box_color};'>"
                        f"<div style='font-size:0.7rem;color:#555;'>{_escape_html_feed(_label)}</div>"
                        f"<div style='font-size:1.2rem;font-weight:bold;color:#111;'>{_qty_label}</div>"
                        f"<div style='font-size:0.65rem;color:#777;'>{_escape_html_feed(_latest_date)}</div>"
                        "</div>"
                        f"{_limit_caption_html}"
                        "</div>"
                    )
                st.markdown(f"**{title}**")
                st.markdown(
                    f"<div style='display:flex;flex-wrap:wrap;justify-content:center;'>{boxes_html}</div>",
                    unsafe_allow_html=True,
                )

            st.markdown("---")
            _render_feed_row("🐟 NANAMI FEED", NANAMI_FEED_ORDER, limit_factors=NANAMI_LIMIT_FACTORS,
                              limit_density=_vannamei_total_density)
            st.markdown("")
            _render_feed_row("🐟 EGO FEED", EGO_FEED_ORDER, limit_factors=EGO_LIMIT_FACTORS,
                              limit_density=_monodon_total_density)

# =========================================================================
# ALL HARVEST DETAILS — every row (across ALL customers/farms/ponds in the
# Google Sheet, not just the one selected above) that has a non-blank
# value in EITHER harvest slot: Harvest Date/Type (the first harvest) or
# Harvest Date 2/Type 2 (a second harvest for the same pond row).
#
# A sheet row that has BOTH slots filled in (a Partial harvest followed
# later by a Full harvest on the same pond record) is shown here as TWO
# SEPARATE ROWS — one per harvest event — so each can be reviewed and
# removed on its own via the recycle bin, without affecting the other
# harvest event on that same underlying sheet row. This split is purely a
# display-time thing: nothing is duplicated, merged, or deleted in the
# Google Sheet because of it.
#
# VIEW-ONLY: unlike the full manager app, this table has NO recycle-bin /
# delete control — Technical Officers & Marketing Managers can only view
# these records here, never remove one. A harvest event already flagged
# 'H' (Harvest Status / Harvest Status 2) by the full manager app is still
# hidden from this table (same read-only filter as before), but nothing on
# this page can set that flag itself.
#
# This is the last section in the Marketing Manager view — the Zone-Wise
# Harvest breakdown, Running List, and Species-wise Pond Summary sections
# from the full manager app are intentionally not included here.
# =========================================================================
st.markdown("---")
st.markdown("#### 🌾 All Harvest Details")

df_all_records = load_data()
_harvest_cols_needed = {"Harvest Date", "Harvest Type", "Harvest Date 2", "Harvest Type 2"}
if len(df_all_records) > 0 and _harvest_cols_needed.issubset(df_all_records.columns):
    _harvest_mask = (
        (df_all_records["Harvest Date"].astype(str).str.strip() != "")
        | (df_all_records["Harvest Type"].astype(str).str.strip() != "")
        | (df_all_records["Harvest Date 2"].astype(str).str.strip() != "")
        | (df_all_records["Harvest Type 2"].astype(str).str.strip() != "")
    )
    df_harvest_source = df_all_records[_harvest_mask].copy()
else:
    df_harvest_source = pd.DataFrame(columns=COLUMN_ORDER)

if len(df_harvest_source) > 0:
    # "DOC" and "Date" below are computed ONCE per underlying sheet row
    # (unchanged formulas — DOC checks whichever slot's Type says "Full",
    # 2nd slot first; Date uses the Timestamp's own date) and then carried
    # onto BOTH split rows for that sheet row, since they describe the
    # saved record as a whole rather than one harvest slot specifically.
    def _harvest_doc_display(row):
        try:
            _doc_num = int(float(row.get("DOC")))
        except (TypeError, ValueError):
            return row.get("DOC", "")
        _row_date = pd.to_datetime(row.get("Date"), errors="coerce")
        if pd.isna(_row_date):
            return row.get("DOC", "")
        _t2 = str(row.get("Harvest Type 2", "")).strip().lower()
        _t1 = str(row.get("Harvest Type", "")).strip().lower()
        _full_harvest_date_str = ""
        if "full" in _t2:
            _full_harvest_date_str = str(row.get("Harvest Date 2", "")).strip()
        elif "full" in _t1:
            _full_harvest_date_str = str(row.get("Harvest Date", "")).strip()
        if _full_harvest_date_str:
            _full_harvest_date = pd.to_datetime(_full_harvest_date_str, errors="coerce")
            if pd.notna(_full_harvest_date):
                return str(_doc_num + (_full_harvest_date - _row_date).days)
        return str(_doc_num + (pd.Timestamp(date.today()) - _row_date).days)

    df_harvest_source["DOC"] = df_harvest_source.apply(_harvest_doc_display, axis=1)

    if "Timestamp" in df_harvest_source.columns:
        _harvest_timestamp_date = pd.to_datetime(
            df_harvest_source["Timestamp"], errors="coerce"
        ).dt.strftime("%Y-%m-%d")
        df_harvest_source["Date"] = _harvest_timestamp_date.fillna(df_harvest_source["Date"])

    # ---- split each qualifying sheet row into one row per filled harvest
    # slot. Each split row carries a "_SlotKey" (Timestamp + which slot)
    # used only internally to track recycle-bin deletions below — it is
    # never shown in the table.
    _split_rows = []
    for _, _r in df_harvest_source.iterrows():
        _status1 = str(_r.get("Harvest Status", "")).strip().upper()
        _status2 = str(_r.get("Harvest Status 2", "")).strip().upper()
        _slot1_filled = (
            str(_r.get("Harvest Date", "")).strip() != "" or str(_r.get("Harvest Type", "")).strip() != ""
        )
        _slot2_filled = (
            str(_r.get("Harvest Date 2", "")).strip() != "" or str(_r.get("Harvest Type 2", "")).strip() != ""
        )
        if _slot1_filled and _status1 != "H":
            _row1 = _r.to_dict()
            _row1["_SlotKey"] = f"{_r.get('Timestamp', '')}__1"
            _split_rows.append(_row1)
        if _slot2_filled and _status2 != "H":
            _row2 = _r.to_dict()
            _row2["_SlotKey"] = f"{_r.get('Timestamp', '')}__2"
            _row2["Harvest Date"] = _r.get("Harvest Date 2", "")
            _row2["Harvest Type"] = _r.get("Harvest Type 2", "")
            _row2["Harvest KG"] = _r.get("Harvest KG 2", "")
            _row2["Harvest ABW"] = _r.get("Harvest ABW 2", "")
            _split_rows.append(_row2)

    df_harvest_all = (
        pd.DataFrame(_split_rows) if _split_rows
        else df_harvest_source.iloc[0:0].assign(_SlotKey=pd.Series(dtype=str))
    )
else:
    df_harvest_all = pd.DataFrame(columns=COLUMN_ORDER)

if len(df_harvest_all) > 0:
    if "Date" in df_harvest_all.columns:
        df_harvest_all["_ParsedDate"] = pd.to_datetime(df_harvest_all["Date"], errors="coerce")
        _harvest_sort_cols = [c for c in ["Customer", "Farm Name with Code", "Pond Number"]
                               if c in df_harvest_all.columns] + ["_ParsedDate"]
        df_harvest_all = df_harvest_all.sort_values(by=_harvest_sort_cols).drop(columns=["_ParsedDate"])

    # "Estimated Harvest Value" — a self-contained per-row estimate:
    #   price per KG = 1500 + 20 for every 1g of ABW above 10
    #   Estimated Harvest Value = price per KG * Harvest KG
    # e.g. Harvest KG 1200, ABW 13 -> (1500 + 20*(13-10)) * 1200.
    #
    # Harvest KG can be a combined figure across several ponds written as
    # "1500 (3)" (1500 total split across 3 ponds) — same pattern already
    # parsed elsewhere in this file (Pond Layout's _parse_pond_harvest_kg)
    # — so that's parsed into a per-pond share (1500 / 3) here too, via a
    # local copy of that same parser so this section stays self-contained.
    # Harvest ABW can likewise be a range like "9-11" — parsed as its
    # midpoint, (9+11)/2 = 10.
    def _harvest_value_parse_kg(raw_value):
        _s = str(raw_value).strip()
        if not _s:
            return float("nan")
        _match = re.match(r"^([\d,]+(?:\.\d+)?)\s*\(\s*(\d+)\s*\)\s*$", _s)
        if _match:
            _total = pd.to_numeric(_match.group(1).replace(",", ""), errors="coerce")
            _count = pd.to_numeric(_match.group(2), errors="coerce")
            if pd.notna(_total) and pd.notna(_count) and _count > 0:
                return _total / _count
            return float("nan")
        return pd.to_numeric(_s.replace(",", ""), errors="coerce")

    def _harvest_value_parse_abw(raw_value):
        _s = str(raw_value).strip()
        if not _s:
            return float("nan")
        _range_match = re.match(r"^(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)$", _s)
        if _range_match:
            _lo = pd.to_numeric(_range_match.group(1), errors="coerce")
            _hi = pd.to_numeric(_range_match.group(2), errors="coerce")
            if pd.notna(_lo) and pd.notna(_hi):
                return (_lo + _hi) / 2
            return float("nan")
        return pd.to_numeric(_s, errors="coerce")

    def _harvest_estimated_value(row):
        _kg_val = _harvest_value_parse_kg(row.get("Harvest KG", ""))
        _abw_val = _harvest_value_parse_abw(row.get("Harvest ABW", ""))
        if pd.isna(_kg_val) or pd.isna(_abw_val):
            return ""
        _price_per_kg = 1500 + 20 * (_abw_val - 10)
        return f"{_price_per_kg * _kg_val:,.2f}"

    df_harvest_all["Estimated Harvest Value"] = df_harvest_all.apply(_harvest_estimated_value, axis=1)

    # NOTE: "Cycle Type" intentionally left out of this table's display
    # columns — same as the full manager app. "Harvest Date 2" /
    # "Harvest Type 2" / "Harvest KG 2" / "Harvest ABW 2" are also left
    # out now — each harvest slot gets its own row above, so the single
    # "Harvest Date/Type/KG/ABW" columns already carry whichever slot
    # that row represents.
    _harvest_display_cols = ["Customer", "Farm Name with Code", "Pond Number", "Date", "DOC",
                              "Species Culture", "Harvest Date", "Harvest Type",
                              "Harvest KG", "Harvest ABW", "Estimated Harvest Value",
                              "Harvest Submitted Date", "Technician"]
    _harvest_display_cols = [c for c in _harvest_display_cols if c in df_harvest_all.columns]

    # NOTE: This app is a VIEW-ONLY app for Technical Officers & Marketing
    # Managers — unlike the full manager app, there is intentionally no
    # recycle-bin / delete affordance here. The table below is a plain
    # read-only st.dataframe; nothing on this page can flag or hide a
    # harvest record in the Google Sheet.
    _harvest_full_cols = ["_SlotKey", "Timestamp"] + _harvest_display_cols
    df_harvest_view_source = df_harvest_all[_harvest_full_cols].reset_index(drop=True)

    # Manual Sort by / Order controls (kept from before, purely for
    # viewing convenience). Defaults to "Harvest Submitted Date" /
    # Descending so the most recently submitted harvests show up first.
    _hsort_col1, _hsort_col2 = st.columns(2)
    with _hsort_col1:
        _default_sort_idx = (
            _harvest_display_cols.index("Harvest Submitted Date")
            if "Harvest Submitted Date" in _harvest_display_cols else 0
        )
        _harvest_sort_by = st.selectbox(
            "Sort by", options=_harvest_display_cols, index=_default_sort_idx, key="harvest_sort_by"
        )
    with _hsort_col2:
        _harvest_sort_order = st.selectbox(
            "Order", options=["Ascending", "Descending"], index=1, key="harvest_sort_order"
        )

    def _harvest_sort_key(series):
        numeric = pd.to_numeric(series, errors="coerce")
        if numeric.notna().sum() >= max(1, len(series) * 0.5):
            return numeric
        parsed_dt = pd.to_datetime(series, errors="coerce")
        if parsed_dt.notna().sum() >= max(1, len(series) * 0.5):
            return parsed_dt
        return series.astype(str).str.lower()

    df_harvest_view_source = (
        df_harvest_view_source.assign(_SortKey=_harvest_sort_key(df_harvest_view_source[_harvest_sort_by]))
        .sort_values(by="_SortKey", ascending=(_harvest_sort_order == "Ascending"), na_position="last")
        .drop(columns=["_SortKey"])
        .reset_index(drop=True)
    )

    st.dataframe(
        df_harvest_view_source[_harvest_display_cols],
        use_container_width=True,
        hide_index=True,
    )
    st.caption(f"{len(df_harvest_view_source)} harvest record(s) shown.")
else:
    st.info("No harvest details recorded yet.")

# =========================================================================
# LAST VISIT DATE REPORT. Ported as-is from the full manager app
# (manager.py). For every Customer + Farm, shows:
#   Customer Name | Farm Name with Code | Zone | Status |
#   Data Entered Latest Date | Due Date
#
# Status = "FULL H" when every pond that farm has ever had a saved record
# for is currently at Full Harvest (same per-pond Full Harvest check used
# throughout this file: Harvest Type 2 first, then Harvest Type, on that
# pond's own most recent saved record) — otherwise "Running".
#
# Data Entered Latest Date = the most recent Date across ALL of that
# farm's saved records (any pond, any row) — i.e. the last time anything
# was entered for this farm.
#
# Due Date = days elapsed between today and Data Entered Latest Date
# (today's date minus that date, in days).
#
# Only rows with Status = "Running" AND Due Date > 7 are shown, so this
# report only surfaces farms that are overdue for a visit — farms at
# FULL H, or Running farms visited within the last 7 days, are left out.
#
# Entirely read-only, self-contained (own local Zone lookup and Full
# Harvest check), so it works on its own regardless of the sections above.
# =========================================================================
st.markdown("---")
st.markdown("#### 🗓️ Last Visit Date Report")

df_all_for_last_visit = load_data()
_last_visit_required = {"Customer", "Farm Name with Code", "Pond Number", "Date",
                         "Harvest Type", "Harvest Type 2"}
if len(df_all_for_last_visit) > 0 and _last_visit_required.issubset(df_all_for_last_visit.columns):
    df_all_for_last_visit = df_all_for_last_visit.copy()
    df_all_for_last_visit["_ParsedDate"] = pd.to_datetime(df_all_for_last_visit["Date"], errors="coerce")

    # Latest saved record per Customer+Farm+Pond, same rule used elsewhere
    # in this file — used only to determine each pond's Full Harvest
    # status for the farm-level "Status" column below.
    _latest_per_pond_last_visit = (
        df_all_for_last_visit.dropna(subset=["_ParsedDate"])
        .sort_values("_ParsedDate")
        .groupby(["Customer", "Farm Name with Code", "Pond Number"], as_index=False)
        .last()
    )

    def _is_full_harvest_pond_last_visit(prow):
        _t = str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()
        return "full" in _t.lower()

    _latest_per_pond_last_visit["_IsFullH"] = _latest_per_pond_last_visit.apply(
        _is_full_harvest_pond_last_visit, axis=1
    )
    _farm_full_h_status_last_visit = (
        _latest_per_pond_last_visit.groupby(["Customer", "Farm Name with Code"])
        .agg(_TotalPonds=("Pond Number", "nunique"), _FullHPonds=("_IsFullH", "sum"))
        .reset_index()
    )
    _farm_full_h_status_last_visit["Status"] = _farm_full_h_status_last_visit.apply(
        lambda r: "FULL H" if r["_FullHPonds"] >= r["_TotalPonds"] and r["_TotalPonds"] > 0 else "Running",
        axis=1,
    )

    # Data Entered Latest Date — the most recent Date across ALL saved
    # records for that farm (any pond, any row), not just the latest
    # record per pond.
    _farm_latest_date = (
        df_all_for_last_visit.dropna(subset=["_ParsedDate"])
        .groupby(["Customer", "Farm Name with Code"])["_ParsedDate"]
        .max()
        .reset_index()
        .rename(columns={"_ParsedDate": "_LatestDateParsed"})
    )

    _farm_last_visit = _farm_full_h_status_last_visit[
        ["Customer", "Farm Name with Code", "Status"]
    ].merge(_farm_latest_date, on=["Customer", "Farm Name with Code"], how="left")

    _today_last_visit = pd.Timestamp(date.today())
    _farm_last_visit["Data Entered Latest Date"] = _farm_last_visit["_LatestDateParsed"].dt.strftime(
        "%Y-%m-%d"
    ).fillna("-")
    # "_DueDateNum" (numeric days-elapsed, kept only for filtering below)
    # is computed alongside the display "Due Date" string so a farm with
    # no parsed date at all (shown as "-") is treated as not overdue
    # rather than crashing the > 7 comparison.
    _farm_last_visit["_DueDateNum"] = _farm_last_visit["_LatestDateParsed"].apply(
        lambda d: (_today_last_visit - d).days if pd.notna(d) else None
    )
    _farm_last_visit["Due Date"] = _farm_last_visit["_DueDateNum"].apply(
        lambda n: str(n) if n is not None else "-"
    )
    _farm_last_visit = _farm_last_visit.drop(columns=["_LatestDateParsed"])

    # Only farms that are still Running AND overdue by more than 7 days
    # get shown in this report — FULL H farms and farms visited within
    # the last 7 days are filtered out here, before the Zone filter below.
    _farm_last_visit = _farm_last_visit[
        (_farm_last_visit["Status"] == "Running")
        & (_farm_last_visit["_DueDateNum"].notna())
        & (_farm_last_visit["_DueDateNum"] > 7)
    ].drop(columns=["_DueDateNum"])

    # Attach Zone (from Customer List.xlsx), same lookup pattern used
    # elsewhere in this file.
    _zone_lookup_last_visit = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
        subset=["Customer Name", "Farm Name with Code"]
    ).rename(columns={"Customer Name": "Customer"})
    _farm_last_visit = _farm_last_visit.merge(
        _zone_lookup_last_visit, on=["Customer", "Farm Name with Code"], how="left"
    )
    _farm_last_visit = _farm_last_visit.rename(columns={"Customer": "Customer Name"})

    _last_visit_display_cols = [
        "Customer Name", "Farm Name with Code", "Zone", "Status",
        "Data Entered Latest Date", "Due Date",
    ]

    _zones_last_visit = sorted(
        {str(z).strip() for z in _farm_last_visit["Zone"].tolist()
         if str(z).strip() and str(z).strip().lower() != "nan"}
    )
    if _zones_last_visit:
        _selected_zones_last_visit = st.multiselect(
            "Select Zone(s)     ", options=_zones_last_visit, default=_zones_last_visit,
            key="last_visit_zone_filter"
        )
        if not _selected_zones_last_visit:
            st.info("Select at least one zone above to display the last visit date report.")
        else:
            _filtered_last_visit = _farm_last_visit[
                _farm_last_visit["Zone"].astype(str).str.strip().isin(_selected_zones_last_visit)
            ].sort_values(by=["Customer Name", "Farm Name with Code"])
            st.dataframe(
                _filtered_last_visit[_last_visit_display_cols], use_container_width=True, hide_index=True
            )
            st.caption(f"{len(_filtered_last_visit)} farm(s) shown.")
    else:
        _farm_last_visit = _farm_last_visit.sort_values(by=["Customer Name", "Farm Name with Code"])
        st.dataframe(_farm_last_visit[_last_visit_display_cols], use_container_width=True, hide_index=True)
        st.caption("No Zone information found on the customer list — showing unfiltered.")
else:
    st.info("No records available yet to build the last visit date report.")

st.markdown("---")
st.markdown(
    "<p style='text-align: center; color: gray;'>KMN Aqua Services - Water Quality Monitoring System "
    "(Marketing Manager & Technical Officers View — read only)</p>",
    unsafe_allow_html=True,
)
