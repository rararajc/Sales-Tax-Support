import calendar
from datetime import date
from io import BytesIO
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from supabase import Client, create_client

st.set_page_config(
    page_title="JY Sales Tax",
    page_icon="app_icon.png",
    layout="centered",
)

# --- SETUP ---
URL = st.secrets["SUPABASE_URL"]
KEY = st.secrets["SUPABASE_KEY"]
supabase: Client = create_client(URL, KEY)

st.set_page_config(page_title="JY Sales Tax & Excel Sum Pro", layout="wide")

# --- SESSION STATE ---
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.username = ""
    st.session_state.role = ""
if "is_locked" not in st.session_state:
    st.session_state.is_locked = False


# --- HELPERS ---
def _find_col(cmap: dict, candidates: tuple[str, ...]) -> str | None:
    for cand in candidates:
        if cand in cmap:
            return cmap[cand]
    return None


def _norm_val(series: pd.Series) -> pd.Series:
    return (
        series.fillna("")
        .astype(str)
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
        .str.replace(r"[\s\-\*]+", "", regex=True)
        .str.upper()
    )


def build_oos_key(df: pd.DataFrame) -> tuple[pd.Series, list[str]]:
    """Returns (key_series, missing_columns_list)."""
    cmap = {c.strip().upper(): c for c in df.columns}
    name_c = _find_col(cmap, ("CARDHOLDER NAME", "CARDHOLDER", "CUSTOMER NAME", "NAME"))
    card_c = _find_col(cmap, ("CARD", "CARD TYPE", "BRAND", "PAYMENT METHOD"))
    no_c = _find_col(cmap, ("CARD NO", "CARD NO.", "CARD NUMBER", "ACCOUNT", "LAST 4", "LAST4"))

    missing = []
    if not name_c:
        missing.append("Cardholder Name")
    if not card_c:
        missing.append("Card")
    if not no_c:
        missing.append("Card No")

    if missing:
        return pd.Series([""] * len(df), index=df.index), missing

    key = _norm_val(df[name_c]) + "|" + _norm_val(df[card_c]) + "|" + _norm_val(df[no_c])
    return key, []


def build_tx_key(df: pd.DataFrame, date_col: str, amt_col: str) -> pd.Series:
    """Stable key to recognize previously finalized/locked rows in future uploads."""
    oos_key, _ = build_oos_key(df)
    d_part = pd.to_datetime(df[date_col], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    a_part = pd.to_numeric(df[amt_col], errors="coerce").fillna(0.0).map(lambda x: f"{x:.2f}")
    return d_part + "|" + a_part + "|" + oos_key


def load_finalized_map() -> tuple[dict, set]:
    """Loads saved overrides and locked periods from Supabase."""
    try:
        res = supabase.table("finalized_transactions").select("*").execute()
        rows = res.data or []
        tx_map = {r["tx_key"]: r for r in rows}
        locked_periods = {r["period"] for r in rows if r.get("period")}
        return tx_map, locked_periods
    except Exception:
        return {}, set()


def save_finalized_period(
    df_period: pd.DataFrame,
    period_label: str,
    date_col: str,
    amt_col: str,
    tax_rate: float,
    username: str,
) -> None:
    deduped = {}
    for _, row in df_period.iterrows():
        tx_key = str(row["_tx_key"])
        deduped[tx_key] = {
            "tx_key": tx_key,
            "period": period_label,
            "tx_date": str(row[date_col]),
            "amount": float(row[amt_col]),
            "taxable_flag": int(row['Taxable Y"1"/N"0"']),
            "notes": str(row["Notes (alteration / out of state / override)"] or ""),
            "tax_rate": float(tax_rate),
            "nontaxable_amount": float(row["Nontaxable Amount"]),
            "taxable_amount": float(row["Taxable Amount"]),
            "tax_amount": float(row["Tax Amount"]),
            "total_amount": float(row["Total Amount"]),
            "locked_by": username,
        }
    records = list(deduped.values())
    if records:
        supabase.table("finalized_transactions").upsert(records, on_conflict="tx_key").execute()


def delete_finalized_period(period_label: str) -> None:
    supabase.table("finalized_transactions").delete().eq("period", period_label).execute()


def read_uploaded_table(uploaded_file) -> pd.DataFrame:
    if uploaded_file.name.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file)
    return pd.read_excel(uploaded_file)

def read_oos_table(uploaded_file) -> pd.DataFrame:
    """Reads an Out of State file and auto-detects the header row (e.g., row 4)."""
    is_csv = uploaded_file.name.lower().endswith(".csv")
    raw = pd.read_csv(uploaded_file, header=None) if is_csv else pd.read_excel(uploaded_file, header=None)

    header_idx = 0
    for idx in range(min(15, len(raw))):
        vals = {str(v).strip().upper() for v in raw.iloc[idx].tolist()}
        if any(k in vals for k in ("CARDHOLDER NAME", "CARDHOLDER", "CARD NO", "CARD NUMBER")):
            header_idx = idx
            break

    df = raw.iloc[header_idx + 1 :].copy()
    df.columns = [str(c).strip() for c in raw.iloc[header_idx].tolist()]
    return df.reset_index(drop=True)

def calc_legacy_sums(df_dict: dict) -> tuple[float, float, float]:
    w_sum, d_sum = 0.0, 0.0
    for df in df_dict.values():
        nums = pd.to_numeric(df.values.flatten(), errors="coerce")
        nums = nums[~pd.isna(nums)]
        for n in nums:
            if n % 1 == 0:
                w_sum += float(n)
            else:
                d_sum += float(n)
    return w_sum, d_sum, w_sum + d_sum


def build_excel_bytes(
    df_raw: pd.DataFrame,
    df_edited: pd.DataFrame,
    tax_rate: float,
    discount_rate: float,
    period_start: date,
    period_end: date,
    period_label: str,
    manual_st1: dict,
    lock_sheets: bool,
    saved_map: dict | None = None,
) -> bytes:
    saved_map = saved_map or {}   # <--- Put it right here
    wb = Workbook()
    bold = Font(bold=True)

    # TAB 1: Raw Data (untouched)
    ws_raw = wb.active
    ws_raw.title = "Raw Data"
    for row in dataframe_to_rows(df_raw, index=False, header=True):
        ws_raw.append(row)

    # TAB 2: Cleaned (funded rows only, with user edits)
    ws_clean = wb.create_sheet(title="Cleaned")
    base_cols = [
        c
        for c in df_edited.columns
        if c not in (
            "_tx_key",
            'Taxable Y"1"/N"0"',
            "Nontaxable Amount",
            "Taxable Amount",
            "Tax Amount",
            "Total Amount",
            "Notes (alteration / out of state / override)",
        )
    ]
    clean_export = df_edited[base_cols].copy()
    for row in dataframe_to_rows(clean_export, index=False, header=True):
        ws_clean.append(row)

    header = [cell.value for cell in ws_clean[1]]
    cmap = {str(h).strip().upper(): i + 1 for i, h in enumerate(header) if h is not None}
    date_idx = cmap.get("DATE")
    amt_idx = cmap.get("AMOUNT")
    fee_idx = cmap.get("FEE")

    base_col = len(header)
    yn_col = base_col + 1
    nontaxable_col = base_col + 2
    taxable_col = base_col + 3
    tax_col = base_col + 4
    total_col = base_col + 5
    notes_col = base_col + 6
    rate_col = notes_col + 2

    ws_clean.cell(1, yn_col, 'Taxable Y"1"/N"0"').font = bold
    ws_clean.cell(1, nontaxable_col, "Nontaxable Amount").font = bold
    ws_clean.cell(1, taxable_col, "Taxable Amount").font = bold
    ws_clean.cell(1, tax_col, "Tax Amount").font = bold
    ws_clean.cell(1, total_col, "Total Amount").font = bold
    ws_clean.cell(1, notes_col, "Notes (alteration / out of state / override)").font = bold

    ws_clean.cell(1, rate_col, "Sales Tax Rate").font = bold
    rate_cell = ws_clean.cell(2, rate_col, tax_rate)
    rate_cell.number_format = "0.0%"
    rate_ref = f"${get_column_letter(rate_col)}$2"

    date_ltr = get_column_letter(date_idx) if date_idx else "A"
    amt_ltr = get_column_letter(amt_idx)
    yn_ltr = get_column_letter(yn_col)
    taxable_ltr = get_column_letter(taxable_col)
    tax_ltr = get_column_letter(tax_col)
    total_ltr = get_column_letter(total_col)

    last_row = ws_clean.max_row
    tx_keys = (
        df_edited["_tx_key"].tolist()
        if "_tx_key" in df_edited.columns
        else [None] * len(df_edited)
    )
    yn_values = df_edited['Taxable Y"1"/N"0"'].tolist()
    note_values = df_edited["Notes (alteration / out of state / override)"].tolist()

    for r in range(2, last_row + 1):
        if date_idx:
            ws_clean.cell(r, date_idx).number_format = "MM/DD/YYYY"
        if amt_idx:
            ws_clean.cell(r, amt_idx).number_format = "0.00"
        if fee_idx:
            ws_clean.cell(r, fee_idx).number_format = "0.00"

        ws_clean.cell(r, yn_col, int(yn_values[r - 2]))

        row_key = tx_keys[r - 2]
        saved_row = saved_map.get(row_key) if row_key is not None else None
        has_frozen_amounts = (
            saved_row is not None
            and saved_row.get("taxable_amount") is not None
            and saved_row.get("tax_amount") is not None
            and saved_row.get("total_amount") is not None
            and saved_row.get("nontaxable_amount") is not None
        )

        if has_frozen_amounts:
            # LOCKED ROW: write saved static numbers
            c_nontaxable = ws_clean.cell(r, nontaxable_col, float(saved_row["nontaxable_amount"]))
            c_taxable = ws_clean.cell(r, taxable_col, float(saved_row["taxable_amount"]))
            c_tax = ws_clean.cell(r, tax_col, float(saved_row["tax_amount"]))
            c_total = ws_clean.cell(r, total_col, float(saved_row["total_amount"]))
        else:
            # UNLOCKED ROW: keep live Excel formulas linked to Sales Tax Rate cell
            c_nontaxable = ws_clean.cell(
                r, nontaxable_col, f"=IF({yn_ltr}{r}=0,{amt_ltr}{r},0)"
            )
            c_taxable = ws_clean.cell(
                r, taxable_col, f"=IF({yn_ltr}{r}=1,{amt_ltr}{r}/(1+{rate_ref}),0)"
            )
            c_tax = ws_clean.cell(
                r, tax_col, f"=IF({yn_ltr}{r}=1,{taxable_ltr}{r}*{rate_ref},0)"
            )
            c_total = ws_clean.cell(
                r, total_col, f"={taxable_ltr}{r}+{tax_ltr}{r}"
            )

        c_nontaxable.number_format = "0.00"
        c_taxable.number_format = "0.00"
        c_tax.number_format = "0.00"
        c_total.number_format = "0.00"

        ws_clean.cell(r, notes_col, str(note_values[r - 2] or ""))

    # TAB 3: Form ST-1 (whole dollars except % rates)
    ws_st1 = wb.create_sheet(title="Form ST-1")
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    ws_st1.cell(1, 1, "Illinois Form ST-1 (Draft - Funded Only)").font = Font(bold=True, size=14)
    ws_st1.cell(2, 1, "Filing Period (Prior Month)").font = bold
    ws_st1.cell(2, 2, period_label)
    ws_st1.cell(3, 1, "Period Start").font = bold
    c_start = ws_st1.cell(3, 2, period_start)
    c_start.number_format = "MM/DD/YYYY"
    ws_st1.cell(3, 3, "Period End").font = bold
    c_end = ws_st1.cell(3, 4, period_end)
    c_end.number_format = "MM/DD/YYYY"

    for col_i, title in enumerate(
        ["Section", "Line", "Description", "Amount ($)", "Notes / Formula"], start=1
    ):
        c = ws_st1.cell(5, col_i, title)
        c.font = bold
        c.fill = header_fill

    date_rng = f"'Cleaned'!${date_ltr}$2:${date_ltr}${max(last_row, 2)}"
    total_rng = f"'Cleaned'!${total_ltr}$2:${total_ltr}${max(last_row, 2)}"
    tax_rng = f"'Cleaned'!${tax_ltr}$2:${tax_ltr}${max(last_row, 2)}"

    st1_rows = [
        ("Step 2", "Line 1", "Total Amount (prior month)", f'=ROUND(SUMIFS({total_rng},{date_rng},">="&$B$3,{date_rng},"<="&$D$3),0)', "Sum of Total Amount for period"),
        ("Step 2", "Line 2", "Tax Amount (prior month)", f'=ROUND(SUMIFS({tax_rng},{date_rng},">="&$B$3,{date_rng},"<="&$D$3),0)', "Sum of Tax Amount for period"),
        ("Step 2", "Line 3", "Line 1 minus Line 2", "=ROUND(D6-D7,0)", ""),
        ("Step 3", "Line 4a", "Same as Line 3", "=ROUND(D8,0)", ""),
        ("Step 3", "Line 4b", "Same as Line 2", "=ROUND(D7,0)", ""),
        ("Step 3", "Line 9", "Same as Line 4b", "=ROUND(D10,0)", ""),
        ("Step 4", "Rate", "Discount Rate (editable)", discount_rate, "Editable rate"),
        ("Step 4", "Line 10", "Line 9 × Discount Rate", "=ROUND(D11*D12,0)", "Editable rate in D12"),
        ("Step 4", "Line 11", "Line 9 minus Line 10", "=ROUND(D11-D13,0)", ""),
        ("Step 4", "Line 15", "Line 15 (manual input if any)", manual_st1["l15"], "Manual entry"),
        ("Step 4", "Line 16", "Sum of Lines 11 and 15", "=ROUND(D14+D15,0)", ""),
        ("Step 4", "Line 19", "Line 19 (manual input if any)", manual_st1["l19"], "Manual entry"),
        ("Step 4", "Line 20", "Line 16 minus Line 19", "=ROUND(D16-D17,0)", ""),
        ("Step 4", "Line 21", "Line 21 (manual input if any)", manual_st1["l21"], "Manual entry"),
        ("Step 4", "Line 22", "Line 22 (manual input if any)", manual_st1["l22"], "Manual entry"),
        ("Step 4", "Line 23", "Sum of Lines 20, 21, and 22", "=ROUND(D18+D19+D20,0)", ""),
        ("Step 4", "Line 24", "Line 24 (manual input if any)", manual_st1["l24"], "Manual entry"),
        ("Step 4", "Line 25", "Line 23 minus Line 24", "=ROUND(D21-D22,0)", ""),
    ]

    cur = 6
    for section, line, desc, val, note in st1_rows:
        ws_st1.cell(cur, 1, section)
        ws_st1.cell(cur, 2, line)
        ws_st1.cell(cur, 3, desc)
        cell_val = ws_st1.cell(cur, 4, val)
        cell_val.number_format = "0.00%" if line == "Rate" else "#,##0"
        ws_st1.cell(cur, 5, note)
        cur += 1

    # Schedule A (starts at row 25)
    cur += 1
    ws_st1.cell(cur, 1, "Schedule A")
    ws_st1.cell(cur, 2, "Line 1")
    ws_st1.cell(cur, 3, "Same as Step 2 Line 2")
    ws_st1.cell(cur, 4, "=ROUND(D7,0)").number_format = "#,##0"
    cur += 1

    for i in range(2, 17):
        ws_st1.cell(cur, 1, "Schedule A")
        ws_st1.cell(cur, 2, f"Line {i}")
        ws_st1.cell(cur, 3, f"Deduction line {i} (manual input)")
        ws_st1.cell(cur, 4, manual_st1.get(f"sa{i}", 0)).number_format = "#,##0"
        cur += 1

    ws_st1.cell(cur, 1, "Schedule A")
    ws_st1.cell(cur, 2, "Line 17")
    ws_st1.cell(cur, 3, "Sum of Schedule A Lines 1 through 16")
    ws_st1.cell(cur, 4, "=ROUND(SUM(D25:D40),0)").number_format = "#,##0"
    ws_st1.cell(cur, 4).font = bold
    cur += 1

    ws_st1.cell(cur, 1, "Schedule A")
    ws_st1.cell(cur, 2, "Line 31")
    ws_st1.cell(cur, 3, "Line 31 (manual input if any)")
    ws_st1.cell(cur, 4, manual_st1["sa31"]).number_format = "#,##0"
    cur += 1

    ws_st1.cell(cur, 1, "Schedule A")
    ws_st1.cell(cur, 2, "Line 32")
    ws_st1.cell(cur, 3, "Line 17 plus Line 31")
    ws_st1.cell(cur, 4, "=ROUND(D41+D42,0)").number_format = "#,##0"
    ws_st1.cell(cur, 4).font = bold

    for col_i, w in [(1, 14), (2, 10), (3, 38), (4, 15), (5, 30)]:
        ws_st1.column_dimensions[get_column_letter(col_i)].width = w

    if lock_sheets:
        for ws in wb.worksheets:
            ws.protection.sheet = True
            ws.protection.enable()

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# --- LOGIN ---
# --- LOGIN ---
def login():
    st.markdown(
        """
        <style>
            [data-testid="stForm"] {
                border-radius: 16px;
                padding: 2rem 2rem 1.75rem 2rem;
                box-shadow: 0 8px 30px rgba(0, 0, 0, 0.08);
            }
            .login-badge {
                display: inline-block;
                background: #EEF2FF;
                color: #3730A3;
                font-size: 0.78rem;
                font-weight: 600;
                letter-spacing: 0.04em;
                padding: 4px 12px;
                border-radius: 999px;
                margin-bottom: 0.75rem;
            }
            .login-title {
                font-size: 1.9rem;
                font-weight: 700;
                margin: 0 0 0.25rem 0;
                line-height: 1.2;
            }
            .login-subtitle {
                color: #6B7280;
                font-size: 0.95rem;
                margin: 0 0 1.25rem 0;
            }
            .login-footer {
                text-align: center;
                color: #9CA3AF;
                font-size: 0.8rem;
                margin-top: 1rem;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    _, col_center, _ = st.columns([1, 1.35, 1])

    with col_center:
        st.write("")
        st.write("")
        with st.form("login_form", clear_on_submit=False):
            st.markdown(
                """
                <div style="text-align: center;">
                    <div class="login-badge">ILLINOIS FORM ST-1 PORTAL</div>
                    <h1 class="login-title">Sales Tax Log In</h1>
                    <p class="login-subtitle">Sign in to manage monthly transactions, overrides, and filings.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

            u = st.text_input("Username", placeholder="Enter your username")
            p = st.text_input("Password", type="password", placeholder="Enter your password")
            st.write("")
            submitted = st.form_submit_button("Sign In", type="primary", use_container_width=True)

            if submitted:
                res = supabase.table("users").select("*").eq("username", u).eq("password", p).execute()
                if res.data:
                    st.session_state.logged_in = True
                    st.session_state.username = u
                    st.session_state.role = res.data[0]["role"]
                    st.rerun()
                else:
                    st.error("Invalid username or password.")

        st.markdown(
            '<div class="login-footer">JY Sales Tax & Excel Processor</div>',
            unsafe_allow_html=True,
        )


# --- ADMIN VIEW (Filing Tracker + Streamlined Monthly Records) ---
def admin_view():
    st.header("📊 Admin Dashboard")
    res = supabase.table("logs").select("*").execute()
    if not res.data:
        st.info("No records found.")
        return

    df = pd.DataFrame(res.data)
    date_source = "date_field" if "date_field" in df.columns else "timestamp"
    df[date_source] = pd.to_datetime(df[date_source], errors="coerce")
    df = df.dropna(subset=[date_source]).copy()
    df["Year"] = df[date_source].dt.year
    df["Month"] = df[date_source].dt.to_period("M").astype(str)

    # Clean numeric & filing columns
    df["amount"] = pd.to_numeric(df["amount"], errors="coerce").fillna(0.0)
    df["fee"] = pd.to_numeric(df["fee"], errors="coerce").fillna(0.0)
    if "is_filed" not in df.columns:
        df["is_filed"] = False
    if "date_filed" not in df.columns:
        df["date_filed"] = None
    df["is_filed"] = df["is_filed"].fillna(False).astype(bool)

    all_months = sorted(df["Month"].unique().tolist(), reverse=True)
    all_years = sorted(df["Year"].unique().tolist(), reverse=True)

    # =========================================================================
    # 1. FILING TRACKER
    # =========================================================================
    st.subheader("🗂️ Filing Tracker")

    # Build one summary row per Month for tracking
    tracker_rows = []
    for m in all_months:
        m_df = df[df["Month"] == m]
        is_filed = bool(m_df["is_filed"].any())
        valid_dates = pd.to_datetime(m_df["date_filed"], errors="coerce").dropna()
        date_filed = valid_dates.iloc[0].date() if not valid_dates.empty else None
        tracker_rows.append(
            {
                "Month": m,
                "Status": "Filed" if is_filed else "Not Filed",
                "Filed": is_filed,
                "Date Filed": date_filed,
            }
        )
    tracker_df = pd.DataFrame(tracker_rows)

    fc1, fc2 = st.columns(2)
    selected_tracker_periods = fc1.multiselect(
        "Filter Tracker by Period(s)",
        options=all_months,
        default=all_months,
        key="tracker_periods",
    )
    selected_statuses = fc2.multiselect(
        "Filter by Filing Status",
        options=["Filed", "Not Filed"],
        default=["Filed", "Not Filed"],
        key="tracker_statuses",
    )

    filtered_tracker = tracker_df[
        tracker_df["Month"].isin(selected_tracker_periods)
        & tracker_df["Status"].isin(selected_statuses)
    ][["Month", "Filed", "Date Filed"]].reset_index(drop=True)

    if filtered_tracker.empty:
        st.info("No periods match your selected tracker filters.")
    else:
        edited_tracker = st.data_editor(
            filtered_tracker,
            disabled=["Month"],
            hide_index=True,
            use_container_width=True,
            column_config={
                "Month": st.column_config.TextColumn("Month (YYYY-MM)"),
                "Filed": st.column_config.CheckboxColumn("Filed"),
                "Date Filed": st.column_config.DateColumn("Date Filed", format="MM/DD/YYYY"),
            },
            key="filing_tracker_editor",
        )

        if st.button("💾 Save Filing Tracker Changes", type="primary", key="save_tracker_btn"):
            updated_count = 0
            for _, row in edited_tracker.iterrows():
                m_val = row["Month"]
                filed_val = bool(row["Filed"])
                date_val = row["Date Filed"]

                # Format date_filed cleanly (clear it if unmarked)
                if filed_val and pd.notna(date_val):
                    date_str = pd.to_datetime(date_val).strftime("%Y-%m-%d")
                elif filed_val and pd.isna(date_val):
                    date_str = date.today().strftime("%Y-%m-%d")
                else:
                    date_str = None

                # Compare against original state so we only update changed months
                orig_row = tracker_df[tracker_df["Month"] == m_val].iloc[0]
                orig_date_str = (
                    orig_row["Date Filed"].strftime("%Y-%m-%d")
                    if pd.notna(orig_row["Date Filed"])
                    else None
                )
                if filed_val != bool(orig_row["Filed"]) or date_str != orig_date_str:
                    row_ids = df.loc[df["Month"] == m_val, "id"].tolist()
                    if row_ids:
                        supabase.table("logs").update(
                            {"is_filed": filed_val, "date_filed": date_str}
                        ).in_("id", row_ids).execute()
                        updated_count += 1

            if updated_count > 0:
                st.success(f"Updated filing status for **{updated_count}** period(s).")
                st.rerun()
            else:
                st.info("No changes detected.")

    # =========================================================================
    # 2. ADMIN MONTHLY RECORDS
    # =========================================================================
    st.divider()
    st.subheader("📈 Admin Monthly Records")

    # Build monthly totals and compute Monthly / Annual % using each Year's full total
    monthly = (
        df.groupby(["Year", "Month"], as_index=False)
        .agg(
            Transactions=("id", "count"),
            Total_Amount=("amount", "sum"),
            Total_Fees=("fee", "sum"),
        )
        .sort_values("Month", ascending=False)
    )
    annual_totals = monthly.groupby("Year")["Total_Amount"].transform("sum")
    monthly["Pct_of_Annual"] = monthly.apply(
        lambda r: ((r["Total_Amount"] / annual_totals.loc[r.name]) * 100)
        if annual_totals.loc[r.name] != 0
        else 0.0,
        axis=1,
    )

    # Filters for Admin Monthly Records
    rc1, rc2 = st.columns(2)
    sel_years = rc1.multiselect(
        "Filter by Year(s)",
        options=all_years,
        default=all_years,
        key="rec_years",
    )
    avail_months = monthly[monthly["Year"].isin(sel_years)]["Month"].tolist()
    sel_months = rc2.multiselect(
        "Filter by Month(s)",
        options=avail_months,
        default=avail_months,
        key="rec_months",
    )

    filtered_monthly = monthly[
        monthly["Year"].isin(sel_years) & monthly["Month"].isin(sel_months)
    ].copy()

    if filtered_monthly.empty:
        st.info("No records match your selected filters.")
        return

    # Totals by Year (at the top)
    st.markdown("**Totals by Year**")
    yearly_summary = (
        filtered_monthly.groupby("Year", as_index=False)
        .agg(
            Transactions=("Transactions", "sum"),
            Total_Amount=("Total_Amount", "sum"),
            Total_Fees=("Total_Fees", "sum"),
        )
        .sort_values("Year", ascending=False)
        .rename(
            columns={
                "Total_Amount": "Total Amount ($)",
                "Total_Fees": "Total Fees ($)",
            }
        )
    )
    st.dataframe(
        yearly_summary,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Year": st.column_config.NumberColumn("Year", format="%d"),
            "Transactions": st.column_config.NumberColumn("Transactions", format="%d"),
            "Total Amount ($)": st.column_config.NumberColumn("Total Amount ($)", format="$%,.2f"),
            "Total Fees ($)": st.column_config.NumberColumn("Total Fees ($)", format="$%,.2f"),
        },
    )

    # Monthly Records table (only requested fields + Month)
    st.markdown("**Monthly Breakdown**")
    display_monthly = filtered_monthly[
        ["Month", "Transactions", "Total_Amount", "Total_Fees", "Pct_of_Annual"]
    ].rename(
        columns={
            "Total_Amount": "Total Amount ($)",
            "Total_Fees": "Total Fees ($)",
            "Pct_of_Annual": "Monthly Total / Annual Total",
        }
    )
    st.dataframe(
        display_monthly,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Month": st.column_config.TextColumn("Month"),
            "Transactions": st.column_config.NumberColumn("Transactions", format="%d"),
            "Total Amount ($)": st.column_config.NumberColumn("Total Amount ($)", format="$%,.2f"),
            "Total Fees ($)": st.column_config.NumberColumn("Total Fees ($)", format="$%,.2f"),
            "Monthly Total / Annual Total": st.column_config.NumberColumn(
                "Monthly Total / Annual Total", format="%.2f%%"
            ),
        },
    )


# --- GUIDED SALES TAX WORKFLOW ---
def sales_tax_workflow():
    st.title("🧾 Monthly Sales Tax Workflow (Illinois Form ST-1)")

    # Default prior month filing period
    today = date.today()
    if today.month == 1:
        def_year, def_month = today.year - 1, 12
    else:
        def_year, def_month = today.year, today.month - 1
    last_day = calendar.monthrange(def_year, def_month)[1]

    # STEP 1
    st.subheader("Step 1: Download & Upload Files")
    st.write("On the **3rd of every month**, download all transactions as of today from Intuit Merchant Center.")
    st.link_button(
        "Open Intuit Merchant Center Reporting ↗",
        "https://merchantcenter.intuit.com/msc/portal/reporting",
    )

    col_u1, col_u2 = st.columns(2)
    with col_u1:
        tx_file = st.file_uploader(
            "Upload Intuit Transactions File (CSV or XLSX)",
            type=["csv", "xlsx"],
            key="tx_uploader",
        )
    with col_u2:
        oos_file = st.file_uploader(
            "Upload 'Out of State' Lookup File (optional, CSV/XLSX/XLSM)",
            type=["csv", "xlsx", "xlsm"],
            key="oos_uploader",
        )

    if not tx_file:
        st.info("Upload your Intuit transactions file above to unlock Steps 2–5.")
        return

    df_raw = read_uploaded_table(tx_file)
    col_map = {c.strip().upper(): c for c in df_raw.columns}
    date_col = col_map.get("DATE")
    amt_col = col_map.get("AMOUNT")
    fee_col = col_map.get("FEE")
    status_col = col_map.get("STATUS")

    if not (date_col and amt_col and status_col):
        st.error("The uploaded file must contain 'Date', 'Amount', and 'Status' columns.")
        return

    # STEP 2: Settings & Filtering
    st.divider()
    st.subheader("Step 2: Filing Period, Tax Rate & Cleaning")
    c1, c2, c3, c4 = st.columns(4)
    period_start = c1.date_input("Filing Period Start", value=date(def_year, def_month, 1))
    period_end = c2.date_input("Filing Period End", value=date(def_year, def_month, last_day))
    tax_rate_pct = c3.number_input("Sales Tax Rate (%)", value=10.5, step=0.1, format="%.2f")
    discount_rate_pct = c4.number_input("Discount Rate (%)", value=1.75, step=0.05, format="%.2f")
    tax_rate = tax_rate_pct / 100.0
    discount_rate = discount_rate_pct / 100.0
    period_label = period_start.strftime("%Y-%m")

    df_clean = df_raw[
        df_raw[status_col].astype(str).str.strip().str.lower() == "funded"
    ].copy()
    df_clean[date_col] = pd.to_datetime(df_clean[date_col], errors="coerce").dt.date
    df_clean[amt_col] = pd.to_numeric(
        df_clean[amt_col].astype(str).str.replace(r"[$,]", "", regex=True),
        errors="coerce",
    ).fillna(0.0)
    if fee_col:
        df_clean[fee_col] = pd.to_numeric(
            df_clean[fee_col].astype(str).str.replace(r"[$,]", "", regex=True),
            errors="coerce",
        ).fillna(0.0)

    # Build stable row key for lock persistence
    df_clean["_tx_key"] = build_tx_key(df_clean, date_col, amt_col)

    # Default Taxable Y"1"/N"0": 1 if Amount does NOT end in .00, 0 if it ends in .00
    df_clean['Taxable Y"1"/N"0"'] = (
        df_clean[amt_col].abs().mod(1).round(2) != 0
    ).astype(int)

    # Out of State matching (with clear diagnostics)
    oos_notes = [""] * len(df_clean)
    if oos_file:
        df_oos = read_oos_table(oos_file)
        oos_key_series, oos_missing = build_oos_key(df_oos)
        clean_key_series, clean_missing = build_oos_key(df_clean)

        if oos_missing or clean_missing:
            st.warning(
                f"Out of State match skipped — missing columns: "
                f"Out of State file missing **{oos_missing}**, "
                f"Transactions file missing **{clean_missing}**. "
                f"(Out of State headers found: {list(df_oos.columns)})"
            )
        else:
            oos_keys = set(oos_key_series) - {"", "||"}
            oos_notes = ["out of state" if k in oos_keys else "" for k in clean_key_series]
            matched_cnt = sum(1 for n in oos_notes if n == "out of state")
            st.success(
                f"Out of State file loaded: **{len(oos_keys)}** unique keys → "
                f"matched **{matched_cnt}** funded row(s)."
            )

    df_clean["Notes (alteration / out of state / override)"] = oos_notes

    # Load previously finalized/locked overrides from Supabase
    saved_map, locked_periods = load_finalized_map()
    restored_cnt = 0
    for idx, row in df_clean.iterrows():
        saved = saved_map.get(row["_tx_key"])
        if saved:
            df_clean.at[idx, 'Taxable Y"1"/N"0"'] = int(saved["taxable_flag"])
            df_clean.at[idx, "Notes (alteration / out of state / override)"] = saved.get("notes") or ""
            restored_cnt += 1

    period_is_locked = period_label in locked_periods
    st.session_state.is_locked = period_is_locked

    if restored_cnt:
        st.info(
            f"🔒 Restored **{restored_cnt}** previously finalized/locked row(s) from Supabase. "
            f"Locked months: **{', '.join(sorted(locked_periods))}**"
        )

    st.caption(
        f"Loaded **{len(df_raw)}** total rows → filtered to **{len(df_clean)}** `'funded'` rows."
    )

    # STEP 3 & 4: Review, Filter by Period, Edit & Lock
    st.divider()
    st.subheader("Step 3 & 4: Compare, Add Notes & Lock Finalized Data")

    only_selected_period = st.toggle(
        f"Show only selected period ({period_start.strftime('%m/%d/%Y')} – {period_end.strftime('%m/%d/%Y')})",
        value=True,
    )

    period_mask = (df_clean[date_col] >= period_start) & (df_clean[date_col] <= period_end)
    df_to_edit = df_clean[period_mask].copy() if only_selected_period else df_clean.copy()
    display_cols = [c for c in df_to_edit.columns if c != "_tx_key"]

    if period_is_locked:
        st.success(f"🔒 Period **{period_label}** is finalized and locked in Supabase.")
    else:
        st.info(
            'Edit **Taxable Y"1"/N"0"** (1 or 0) or **Notes** (e.g., `alteration`, `out of state`) directly in the table below.'
        )

    edited_view = st.data_editor(
        df_to_edit[display_cols].reset_index(drop=True),
        disabled=[
            c
            for c in display_cols
            if c not in ('Taxable Y"1"/N"0"', "Notes (alteration / out of state / override)")
        ]
        if not period_is_locked
        else display_cols,
        use_container_width=True,
        key=f"sales_tax_editor_{period_label}_{only_selected_period}",
    )

    # Merge edits back into full df_clean (preserving all locked prior months untouched)
    edited_full = df_clean.copy()
    target_indices = df_to_edit.index.tolist()
    for pos, orig_idx in enumerate(target_indices):
        row_key = edited_full.at[orig_idx, "_tx_key"]
        if row_key not in saved_map:  # Never overwrite already-locked Supabase rows
            edited_full.at[orig_idx, 'Taxable Y"1"/N"0"'] = edited_view.at[pos, 'Taxable Y"1"/N"0"']
            edited_full.at[orig_idx, "Notes (alteration / out of state / override)"] = edited_view.at[
                pos, "Notes (alteration / out of state / override)"
            ]

    # Live calculations (locked rows keep their saved tax rate & amounts)
    row_rates = edited_full["_tx_key"].map(
        lambda k: float(saved_map[k]["tax_rate"])
        if k in saved_map and saved_map[k].get("tax_rate") is not None
        else tax_rate
    )
    is_tax = pd.to_numeric(edited_full['Taxable Y"1"/N"0"'], errors="coerce").fillna(0) == 1
    edited_full["Nontaxable Amount"] = edited_full[amt_col].where(~is_tax, 0.0)
    edited_full["Taxable Amount"] = (edited_full[amt_col] / (1 + row_rates)).where(is_tax, 0.0)
    edited_full["Tax Amount"] = (edited_full["Taxable Amount"] * row_rates).where(is_tax, 0.0)
    edited_full["Total Amount"] = edited_full["Taxable Amount"] + edited_full["Tax Amount"]

    in_period = edited_full[
        (edited_full[date_col] >= period_start) & (edited_full[date_col] <= period_end)
    ]

    m1, m2, m3 = st.columns(3)
    m1.metric("Prior-Month Total Amount", f"${in_period['Total Amount'].sum():,.2f}")
    m2.metric("Prior-Month Taxable Amount", f"${in_period['Taxable Amount'].sum():,.2f}")
    m3.metric("Prior-Month Tax Amount", f"${in_period['Tax Amount'].sum():,.2f}")

    # Monthly Sales Tax Summary
    st.markdown("#### Monthly Sales Tax Summary")
    monthly_df = edited_full.copy()
    monthly_df["Month"] = (
        pd.to_datetime(monthly_df[date_col], errors="coerce").dt.to_period("M").astype(str)
    )

    monthly_summary = (
        monthly_df.groupby("Month", as_index=False)
        .agg(
            **{
                "Taxable Sales Before Tax (A)": ("Taxable Amount", "sum"),
                "Tax Amount": ("Tax Amount", "sum"),
                "Grand Total Sales (B)": (amt_col, "sum"),
            }
        )
        .sort_values("Month")
    )

    monthly_summary["Taxable + Tax"] = (
        monthly_summary["Taxable Sales Before Tax (A)"] + monthly_summary["Tax Amount"]
    )
    monthly_summary["Ratio (A / B)"] = monthly_summary.apply(
        lambda r: (r["Taxable Sales Before Tax (A)"] / r["Grand Total Sales (B)"])
        if r["Grand Total Sales (B)"] != 0
        else 0.0,
        axis=1,
    )

    display_summary = monthly_summary[
        [
            "Month",
            "Taxable Sales Before Tax (A)",
            "Tax Amount",
            "Taxable + Tax",
            "Grand Total Sales (B)",
            "Ratio (A / B)",
        ]
    ].copy()
    display_summary["Taxable Sales Before Tax (A)"] = display_summary["Taxable Sales Before Tax (A)"].map("${:,.2f}".format)
    display_summary["Tax Amount"] = display_summary["Tax Amount"].map("${:,.2f}".format)
    display_summary["Taxable + Tax"] = display_summary["Taxable + Tax"].map("${:,.2f}".format)
    display_summary["Grand Total Sales (B)"] = display_summary["Grand Total Sales (B)"].map("${:,.2f}".format)
    display_summary["Ratio (A / B)"] = display_summary["Ratio (A / B)"].map("{:.2%}".format)

    st.dataframe(display_summary, use_container_width=True, hide_index=True)

    col_l1, col_l2 = st.columns([2, 4])
    if not period_is_locked:
        if col_l1.button(f"🔒 Finalize & Lock {period_label}", type="primary"):
            save_finalized_period(in_period, period_label, date_col, amt_col, tax_rate, st.session_state.username)
            st.session_state.is_locked = True
            st.rerun()
    else:
        if st.session_state.role == "admin" and col_l1.button(f"🔓 Unlock {period_label} (Admin)"):
            delete_finalized_period(period_label)
            st.session_state.is_locked = False
            st.rerun()

    # STEP 5: Draft Illinois Form ST-1 (whole dollars except %)
    st.divider()
    st.subheader(f"Step 5: Draft Illinois Form ST-1 ({period_label}) & Download")

    line1 = round(in_period["Total Amount"].sum())
    line2 = round(in_period["Tax Amount"].sum())
    line3 = round(line1 - line2)
    line4a = line3
    line4b = line2
    line9 = line4b
    line10 = round(line9 * discount_rate)
    line11 = round(line9 - line10)

    with st.expander("Optional Manual ST-1 / Schedule A Inputs"):
        mc1, mc2, mc3 = st.columns(3)
        l15 = mc1.number_input("Line 15", value=0, step=1)
        l19 = mc2.number_input("Line 19", value=0, step=1)
        l21 = mc3.number_input("Line 21", value=0, step=1)
        mc4, mc5, mc6 = st.columns(3)
        l22 = mc4.number_input("Line 22", value=0, step=1)
        l24 = mc5.number_input("Line 24", value=0, step=1)
        sa31 = mc6.number_input("Schedule A Line 31", value=0, step=1)

    line16 = round(line11 + l15)
    line20 = round(line16 - l19)
    line23 = round(line20 + l21 + l22)
    line25 = round(line23 - l24)
    sa1 = line2
    sa17 = sa1
    sa32 = round(sa17 + sa31)

    st1_preview = pd.DataFrame(
        [
            ("Step 2", "Line 1", "Total Amount (prior month)", f"${line1:,}"),
            ("Step 2", "Line 2", "Tax Amount (prior month)", f"${line2:,}"),
            ("Step 2", "Line 3", "Line 1 minus Line 2", f"${line3:,}"),
            ("Step 3", "Line 4a", "Same as Line 3", f"${line4a:,}"),
            ("Step 3", "Line 4b", "Same as Line 2", f"${line4b:,}"),
            ("Step 3", "Line 9", "Same as Line 4b", f"${line9:,}"),
            ("Step 4", "Rate", "Discount Rate", f"{discount_rate_pct:.2f}%"),
            ("Step 4", "Line 10", "Line 9 × Discount Rate", f"${line10:,}"),
            ("Step 4", "Line 11", "Line 9 minus Line 10", f"${line11:,}"),
            ("Step 4", "Line 16", "Sum of Lines 11 and 15", f"${line16:,}"),
            ("Step 4", "Line 20", "Line 16 minus Line 19", f"${line20:,}"),
            ("Step 4", "Line 23", "Sum of Lines 20, 21, and 22", f"${line23:,}"),
            ("Step 4", "Line 25", "Line 23 minus Line 24", f"${line25:,}"),
            ("Schedule A", "Line 1", "Same as Step 2 Line 2", f"${sa1:,}"),
            ("Schedule A", "Line 17", "Sum of Schedule A Lines 1–16", f"${sa17:,}"),
            ("Schedule A", "Line 32", "Line 17 plus Line 31", f"${sa32:,}"),
        ],
        columns=["Section", "Line", "Description", "Amount"],
    )
    st.table(st1_preview)

    manual_st1 = {
        "l15": l15,
        "l19": l19,
        "l21": l21,
        "l22": l22,
        "l24": l24,
        "sa31": sa31,
    }
    excel_bytes = build_excel_bytes(
        df_raw=df_raw,
        df_edited=edited_full,
        tax_rate=tax_rate,
        discount_rate=discount_rate,
        period_start=period_start,
        period_end=period_end,
        period_label=period_label,
        manual_st1=manual_st1,
        lock_sheets=period_is_locked,
        saved_map=saved_map,
    )

    st.download_button(
        label=f"⬇️ Download 3-Tab Excel Workbook ({period_label})",
        data=excel_bytes,
        file_name=f"SalesTax_{period_label}_{'FINAL' if period_is_locked else 'Draft'}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    st.divider()
    st.write("Once your workbook is ready, file your Illinois Form ST-1 on MyTax Illinois:")
    st.link_button(
        "Open MyTax Illinois (File Sales Tax) ↗",
        "https://mytax.illinois.gov/_/",
    )

# --- MAIN APP ---
if not st.session_state.logged_in:
    login()
else:
    st.sidebar.title(f"Welcome, {st.session_state.username}")
    if st.sidebar.button("Logout"):
        st.session_state.logged_in = False
        st.rerun()

    if st.session_state.role == "admin":
        tab_st, tab_calc, tab_admin = st.tabs(
            ["Sales Tax Workflow", "Excel Processor (Original)", "Admin Dashboard"]
        )
    else:
        tab_st, tab_calc = st.tabs(
            ["Sales Tax Workflow", "Excel Processor (Original)"]
        )
        tab_admin = None

    with tab_st:
        sales_tax_workflow()

    with tab_calc:
        st.title("📤 Excel Processor")
        uploaded_file = st.file_uploader("Choose an Excel file", type="xlsx", key="legacy_uploader")

        if uploaded_file:
            df_dict = pd.read_excel(uploaded_file, sheet_name=None)
            w_sum, d_sum, total = calc_legacy_sums(df_dict)

            st.success("Processing Complete!")
            col1, col2, col3 = st.columns(3)
            col1.metric("Whole Sum", f"{w_sum:,.2f}")
            col2.metric("Decimal Sum", f"{d_sum:,.2f}")
            col3.metric("Grand Total", f"{total:,.2f}")

    if tab_admin:
        with tab_admin:
            admin_view()
