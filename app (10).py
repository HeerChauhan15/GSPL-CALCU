import streamlit as st
import pandas as pd
import os
import re
from io import BytesIO
from datetime import date, datetime, timedelta, timezone

COMPANY_NAME = "GUARDIAN SECURITIES PRIVATE LIMITED CALCULATOR"

st.set_page_config(page_title=COMPANY_NAME, page_icon="💰", layout="wide")

# Header banner: company name, product and limits in one block.
HEADER_HTML = f"""
<style>
.gs-head {{ text-align:center; padding:4px 0 18px; margin-bottom:12px;
            border-bottom:3px solid #c9a227; }}
.gs-name {{ color:inherit; font-family:Georgia,'Times New Roman',serif; font-weight:700;
            font-size:clamp(1.35rem,3vw,2.1rem); line-height:1.25; letter-spacing:.02em; }}
.gs-product {{ font-size:1.05rem; opacity:.75; margin-top:6px; }}
.gs-limits {{ display:flex; flex-wrap:wrap; justify-content:center; gap:12px 48px; margin-top:16px; }}
.gs-limits span {{ display:block; font-size:.85rem; opacity:.65; }}
.gs-limits strong {{ display:block; font-size:1.05rem; }}
/* Navy buttons in place of Streamlit's default red */
button[kind="primary"], [data-testid="stBaseButton-primary"] {{
    background:#0f2a4a !important; border-color:#0f2a4a !important; color:#ffffff !important; }}
button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover {{
    background:#1b426f !important; border-color:#c9a227 !important; }}
</style>
<div class="gs-head">
<div class="gs-name">{COMPANY_NAME}</div>
<div class="gs-product">Personal Loan, Reducing Cover</div>
<div class="gs-limits">
<div><span>Sum Assured</span><strong>₹25,000 to ₹30 lakh</strong></div>
<div><span>Tenure</span><strong>2 to 5 years</strong></div>
<div><span>Age</span><strong>18 to 65 years</strong></div>
</div>
</div>
"""
st.markdown(HEADER_HTML, unsafe_allow_html=True)

# GST is fixed and always applied on top of the premium.
GST_RATE_FIXED = 18.0

# ============================================
# PLAN CONFIG: Personal Loan, Reducing cover only
# ============================================
LOAN_TYPE = "Personal Loan"
COVER_TYPE = "Reducing"
RATE_FILE = "sample.xlsx"
SA_MIN, SA_MAX = 25000, 3000000
TENURE_MIN, TENURE_MAX = 2, 5
AGE_MIN, AGE_MAX = 18, 65

# Extra completed months (after completed years) needed to count the next year.
# 6 = "above 5 months". Change to 5 if exactly 5 months should also round up.
AGE_ROUND_UP_FROM_MONTHS = 6


def today_ist():
    """Today's date in India (cloud servers usually run on UTC)."""
    return datetime.now(timezone(timedelta(hours=5, minutes=30))).date()


def calc_age(dob, as_on):
    """Same as Excel DATEDIF(dob, as_on, "y") and DATEDIF(dob, as_on, "ym").
    Returns (rounded age, completed years, extra completed months)."""
    total_months = (as_on.year - dob.year) * 12 + as_on.month - dob.month
    if as_on.day < dob.day:
        total_months -= 1
    years, months = divmod(total_months, 12)
    return years + int(months >= AGE_ROUND_UP_FROM_MONTHS), years, months


def parse_date(value, label):
    """Accepts a real Excel date, or text as DD/MM/YYYY or DD-MM-YYYY."""
    if pd.isna(value):
        raise ValueError(f"{label} missing")
    if isinstance(value, (datetime, date)):
        return date(value.year, value.month, value.day)
    text = str(value).strip().replace("-", "/")
    try:
        return datetime.strptime(text, "%d/%m/%Y").date()
    except ValueError:
        raise ValueError(f"Invalid {label} '{value}' (use DD/MM/YYYY)")


def calc_tenure(loan_start, cover_start, loan_end):
    """Remaining tenure from the cover start date to the loan end date, rounded
    the same way as age. Returns (rounded tenure, years, extra months)."""
    if loan_end <= loan_start:
        raise ValueError("Loan End Date must be after Loan Start Date")
    if cover_start < loan_start:
        raise ValueError("Cover Start Date cannot be before Loan Start Date")
    if cover_start >= loan_end:
        raise ValueError("Cover Start Date must be before Loan End Date")
    return calc_age(cover_start, loan_end)


# ============================================
# GST FORMULA:
#   Premium (Excl. GST) = Rate x (Sum Assured / 1,00,000)
#   GST Amount          = Premium (Excl. GST) x (GST% / 100)
#   Premium (Incl. GST) = Premium (Excl. GST) + GST Amount
# ============================================
def compute_premium_breakdown(base_rate, sum_assured, gst_pct=GST_RATE_FIXED):
    premium_excl_gst = base_rate * (sum_assured / 100000.0)
    gst_amount = premium_excl_gst * (gst_pct / 100.0)
    premium_incl_gst = premium_excl_gst + gst_amount
    return premium_excl_gst, gst_amount, premium_incl_gst


def _norm_name(s):
    return re.sub(r"\s+", "", str(s)).lower()


def resolve_file(fname):
    """Exact match first; otherwise match ignoring spaces/case."""
    if os.path.exists(fname):
        return fname
    target = _norm_name(fname)
    for f in os.listdir("."):
        if _norm_name(f) == target:
            return f
    return None


def load_rate_table():
    path = resolve_file(RATE_FILE)
    if path is None:
        raise FileNotFoundError(
            f"File not found: '{RATE_FILE}'. Please make sure this file is in the GitHub repo."
        )

    raw = pd.read_excel(path, sheet_name="Sheet1", header=None)

    header_row = None
    for i, row in raw.iterrows():
        for val in row.values:
            if isinstance(val, str) and "AGE" in val.upper():
                header_row = i
                break
        if header_row is not None:
            break

    if header_row is None:
        raise ValueError("Could not find AGE/TERM header row in the file.")

    df = pd.read_excel(path, sheet_name="Sheet1", header=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    age_col = df.columns[0]
    df = df.dropna(subset=[age_col])
    df[age_col] = pd.to_numeric(df[age_col], errors='coerce')
    df = df.dropna(subset=[age_col])
    df[age_col] = df[age_col].astype(int)
    df = df.set_index(age_col)

    tenure_map = {}
    for col in df.columns:
        try:
            tenure_map[int(float(col))] = col
        except Exception:
            pass

    return df, tenure_map


def get_rate(df, tenure_map, age, tenure):
    if age not in df.index:
        raise ValueError(f"Age {age} not found in rate table.")
    if tenure not in tenure_map:
        raise ValueError(f"Tenure {tenure} yrs not found in rate table.")
    return float(df.loc[age, tenure_map[tenure]])


def find_column(df, target):
    """Exact (case/space-insensitive) match."""
    target_norm = target.strip().lower().replace(" ", "")
    for col in df.columns:
        col_norm = re.sub(r"\(.*?\)", "", str(col)).strip().lower().replace(" ", "")
        if col_norm == target_norm:
            return col
    return None


def find_sum_assured_columns(df):
    """
    Detects the Sum Assured/Sum Insured column and the Loan Outstanding column.
    Each row uses Sum Assured, falling back to Loan Outstanding when blank.
    """
    sa_col = None
    lo_col = None
    for col in df.columns:
        norm = re.sub(r'[\s_\-/]+', '', str(col).lower())
        if sa_col is None and ('sumassured' in norm or 'suminsured' in norm):
            sa_col = col
        if lo_col is None and ('loanoutstanding' in norm or 'outstandingamount' in norm or 'outstandingloan' in norm
                or norm == 'outstanding' or 'loanos' in norm or norm == 'os'):
            lo_col = col
    return sa_col, lo_col


# ============================================
# MANUAL SECTION
# ============================================
st.subheader("🔢 Individual Premium Calculator")

col1, col2 = st.columns(2)
with col1:
    today = today_ist()
    dob = st.date_input(
        "Date of Birth (DD/MM/YYYY)",
        value=None,
        min_value=date(1900, 1, 1),
        max_value=today,
        format="DD/MM/YYYY",
    )
    age = None
    if dob is not None:
        age, years, months = calc_age(dob, today)
        age_text = (f"**Age: {age}** (actual {years} yrs {months} months "
                    f"as on {today:%d/%m/%Y})")
        if AGE_MIN <= age <= AGE_MAX:
            st.info(age_text)
        else:
            st.error(f"{age_text}. Age must be between {AGE_MIN} and {AGE_MAX}.")
with col2:
    start_date = st.date_input(
        "Loan Start Date (DD/MM/YYYY)", value=None,
        min_value=date(1950, 1, 1), max_value=date(2100, 12, 31), format="DD/MM/YYYY",
    )
    end_date = st.date_input(
        "Loan End Date (DD/MM/YYYY)", value=None,
        min_value=date(1950, 1, 1), max_value=date(2100, 12, 31), format="DD/MM/YYYY",
    )
    cover_date = st.date_input(
        "Cover Start Date (DD/MM/YYYY)", value=None,
        min_value=date(1950, 1, 1), max_value=date(2100, 12, 31), format="DD/MM/YYYY",
    )
    tenure = None
    if cover_date is not None and start_date is not None and end_date is not None:
        try:
            tenure, t_years, t_months = calc_tenure(start_date, cover_date, end_date)
            tenure_text = f"**Remaining tenure: {tenure} years** (actual {t_years} yrs {t_months} months)"
            if TENURE_MIN <= tenure <= TENURE_MAX:
                st.info(tenure_text)
            else:
                st.error(f"{tenure_text}. Tenure must be between {TENURE_MIN} and {TENURE_MAX} years.")
        except ValueError as e:
            st.error(str(e))

sum_assured_manual = st.number_input(
    "Select Sum Assured (₹)",
    min_value=SA_MIN,
    max_value=SA_MAX,
    value=SA_MIN,
    step=1,
    help=f"Enter the exact Sum Assured for this member (₹{SA_MIN:,} to ₹{SA_MAX:,}).",
)

if st.button("Get Rate", type="primary"):
    try:
        if age is None:
            raise ValueError("Please enter the Date of Birth.")
        if not AGE_MIN <= age <= AGE_MAX:
            raise ValueError(f"Age must be between {AGE_MIN} and {AGE_MAX}")
        if tenure is None:
            raise ValueError("Please enter a valid Loan Start Date, Loan End Date and Cover Start Date.")
        if not TENURE_MIN <= tenure <= TENURE_MAX:
            raise ValueError(f"Tenure must be between {TENURE_MIN} and {TENURE_MAX} yrs")
        df_rates, tenure_map = load_rate_table()
        base_rate = get_rate(df_rates, tenure_map, age, tenure)
        premium_excl_gst, gst_amount, premium_incl_gst = compute_premium_breakdown(
            base_rate, sum_assured_manual
        )
        st.success(
            f"✅ {LOAN_TYPE} | {COVER_TYPE} Cover | DOB {dob:%d/%m/%Y} | Age {age} | Tenure {tenure} yrs | "
            f"Sum Assured ₹{sum_assured_manual:,} | GST {GST_RATE_FIXED}%"
        )
        m1, m2, m3 = st.columns(3)
        with m1:
            st.metric("Premium (Excl. GST)", f"₹ {round(premium_excl_gst):,}")
        with m2:
            st.metric(f"GST Amount ({GST_RATE_FIXED:.0f}%)", f"₹ {gst_amount:,.2f}")
        with m3:
            st.metric("Premium (Incl. GST)", f"₹ {premium_incl_gst:,.2f}")
    except Exception as e:
        st.error(f"Error: {e}")

st.divider()

# ============================================
# EXCEL UPLOAD SECTION
# ============================================
head_col, info_col = st.columns([4, 1])
with head_col:
    st.subheader("📂 Group Premium Calculator")
with info_col:
    with st.popover("ℹ️ Excel format", use_container_width=True):
        st.markdown("**Required columns**")
        st.markdown(
            "- **Name**\n"
            "- **DOB** (Date of Birth, DD/MM/YYYY)\n"
            "- **Sum Assured** (or **Loan Outstanding** if blank)\n"
            "- **Loan Start Date** (DD/MM/YYYY)\n"
            "- **Loan End Date** (DD/MM/YYYY)\n"
            "- **Cover Start Date** (optional, overrides the date entered on the page)"
        )
        st.markdown("**Limits**")
        st.markdown(
            f"- Sum Assured: ₹{SA_MIN:,} to ₹{SA_MAX:,}\n"
            f"- Tenure: {TENURE_MIN} to {TENURE_MAX} yrs (cover start date to loan end date)\n"
            f"- Age: {AGE_MIN} to {AGE_MAX} (calculated from DOB)"
        )
        st.caption("Each row uses its own Sum Assured. Rows outside the limits show an ❌ status.")

bulk_cover_date = st.date_input(
    "Cover Start Date for this sheet (DD/MM/YYYY)", value=None,
    min_value=date(1950, 1, 1), max_value=date(2100, 12, 31), format="DD/MM/YYYY",
    help="Used for every row, unless the sheet has its own 'Cover Start Date' column.",
    key="bulk_cover_date",
)

uploaded_file = st.file_uploader("Upload Excel File", type=["xlsx"])

if uploaded_file is not None:
    try:
        df = pd.read_excel(uploaded_file)
        df.columns = [str(c).strip() for c in df.columns]

        st.subheader("Uploaded Data Preview")
        st.dataframe(df.head())

        df_rates, tenure_map = load_rate_table()

        name_col = find_column(df, "Name")
        dob_col = (find_column(df, "DOB") or find_column(df, "Date of Birth")
                   or find_column(df, "D.O.B"))
        start_col = find_column(df, "Loan Start Date") or find_column(df, "Start Date")
        end_col = find_column(df, "Loan End Date") or find_column(df, "End Date")
        sa_col, lo_col = find_sum_assured_columns(df)

        cover_col = find_column(df, "Cover Start Date")

        if not name_col or not dob_col or not start_col or not end_col:
            raise ValueError("Excel must contain mandatory columns: Name, DOB, Loan Start Date and Loan End Date.")
        if not sa_col and not lo_col:
            raise ValueError("Excel must contain a Sum Assured column (e.g. 'Sum Assured', 'Sum Insured') or, failing that, a 'Loan Outstanding' column.")

        # Age is always calculated from DOB, so drop any uploaded age columns.
        df = df.drop(columns=[c for c in df.columns if _norm_name(c) in ("age", "ageason", "tenure", "actualtenure",
                                                               "remainingtenure",
                                                               "actualremainingtenure", "remainingtenure(years)")])
        as_on = today_ist()

        if sa_col:
            df[sa_col] = pd.to_numeric(df[sa_col], errors='coerce')
        if lo_col:
            df[lo_col] = pd.to_numeric(df[lo_col], errors='coerce')

        premiums_excl_gst = []
        gst_amounts = []
        premiums_incl_gst = []
        statuses = []
        sa_used_list = []
        ages = []
        dob_shown = []
        tenures = []
        actual_tenures = []
        start_shown = []
        cover_shown = []
        end_shown = []
        for idx, row in df.iterrows():
            r_age, r_dob = None, row[dob_col]
            r_tenure, r_actual, r_cover = None, None, None
            r_start, r_end = row[start_col], row[end_col]
            try:
                # Age first, so it shows even if another field fails.
                dob_value = parse_date(row[dob_col], "DOB")
                r_dob = f"{dob_value:%d/%m/%Y}"
                if dob_value > as_on:
                    raise ValueError("DOB cannot be in the future")
                r_age = calc_age(dob_value, as_on)[0]

                start_value = parse_date(row[start_col], "Loan Start Date")
                r_start = f"{start_value:%d/%m/%Y}"
                end_value = parse_date(row[end_col], "Loan End Date")
                r_end = f"{end_value:%d/%m/%Y}"
                if cover_col and pd.notna(row[cover_col]):
                    cover_value = parse_date(row[cover_col], "Cover Start Date")
                elif bulk_cover_date is not None:
                    cover_value = bulk_cover_date
                else:
                    raise ValueError("Enter the Cover Start Date")
                r_cover = f"{cover_value:%d/%m/%Y}"
                r_tenure, t_years, t_months = calc_tenure(start_value, cover_value, end_value)
                r_actual = f"{t_years} yrs {t_months} months"

                r_sa = None
                if sa_col and pd.notna(row[sa_col]):
                    r_sa = float(row[sa_col])
                elif lo_col and pd.notna(row[lo_col]):
                    r_sa = float(row[lo_col])

                if r_sa is None:
                    raise ValueError("Sum Assured / Loan Outstanding value missing")
                if r_age < AGE_MIN or r_age > AGE_MAX:
                    raise ValueError(f"Age must be between {AGE_MIN} and {AGE_MAX}")
                if r_tenure < TENURE_MIN or r_tenure > TENURE_MAX:
                    raise ValueError(f"Tenure must be between {TENURE_MIN} and {TENURE_MAX} yrs")
                if r_sa < SA_MIN or r_sa > SA_MAX:
                    raise ValueError(f"Sum Assured must be between ₹{SA_MIN:,} and ₹{SA_MAX:,}")

                r_base = get_rate(df_rates, tenure_map, r_age, r_tenure)
                r_excl, r_gst, r_incl = compute_premium_breakdown(r_base, r_sa)
                premiums_excl_gst.append(round(r_excl))
                gst_amounts.append(round(r_gst, 2))
                premiums_incl_gst.append(round(r_incl, 2))
                statuses.append("✅")
                sa_used_list.append(r_sa)
            except Exception as e:
                premiums_excl_gst.append(None)
                gst_amounts.append(None)
                premiums_incl_gst.append(None)
                statuses.append(f"❌ {e}")
                sa_used_list.append(None)
            ages.append(r_age)
            dob_shown.append(r_dob)
            tenures.append(r_tenure)
            actual_tenures.append(r_actual)
            start_shown.append(r_start)
            cover_shown.append(r_cover)
            end_shown.append(r_end)

        df[dob_col] = dob_shown
        df[start_col] = start_shown
        df[end_col] = end_shown
        df["Cover Start Date Used"] = cover_shown
        df["Actual Remaining Tenure"] = actual_tenures
        df["Remaining Tenure (Years)"] = pd.array(tenures, dtype="Int64")
        df["Age"] = pd.array(ages, dtype="Int64")
        df["Age As On"] = f"{as_on:%d/%m/%Y}"
        df["Sum Assured Used"] = sa_used_list
        df["Premium (Excl. GST)"] = premiums_excl_gst
        df[f"GST Amount ({GST_RATE_FIXED:.0f}%)"] = gst_amounts
        df["Premium (Incl. GST)"] = premiums_incl_gst
        df["Status"] = statuses

        display_sa_col = sa_col if sa_col else lo_col
        core_cols = [
            name_col, dob_col, "Age", "Age As On",
            start_col, end_col, "Cover Start Date Used", "Actual Remaining Tenure",
            "Remaining Tenure (Years)", display_sa_col, "Sum Assured Used",
            "Premium (Excl. GST)", f"GST Amount ({GST_RATE_FIXED:.0f}%)", "Premium (Incl. GST)"
        ]
        extra_cols = [c for c in df.columns if c not in core_cols]
        df = df[core_cols + extra_cols]

        total_excl_gst = pd.to_numeric(pd.Series(premiums_excl_gst), errors='coerce').sum()
        total_gst = pd.to_numeric(pd.Series(gst_amounts), errors='coerce').sum()
        total_incl_gst = pd.to_numeric(pd.Series(premiums_incl_gst), errors='coerce').sum()

        t1, t2, t3 = st.columns(3)
        with t1:
            st.metric("💰 Total Premium (Excl. GST)", f"₹ {round(total_excl_gst):,}")
        with t2:
            st.metric(f"💰 Total GST ({GST_RATE_FIXED:.0f}%)", f"₹ {total_gst:,.2f}")
        with t3:
            st.metric("💰 Grand Total Premium (Incl. GST)", f"₹ {total_incl_gst:,.2f}")

        st.subheader("Rate Lookup Output")
        st.dataframe(df, use_container_width=True)

        total_row = {c: "" for c in df.columns}
        total_row[name_col] = "TOTAL PREMIUM"
        total_row["Premium (Excl. GST)"] = round(total_excl_gst)
        total_row[f"GST Amount ({GST_RATE_FIXED:.0f}%)"] = round(total_gst, 2)
        total_row["Premium (Incl. GST)"] = round(total_incl_gst, 2)
        df_out = pd.concat([df, pd.DataFrame([total_row])], ignore_index=True)

        # Build the file in memory so users never share an output file on the server.
        output = BytesIO()
        df_out.to_excel(output, index=False)

        st.download_button(
            label="⬇ Download Output Excel",
            data=output.getvalue(),
            file_name="Rate_Output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Error: {e}")
