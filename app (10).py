import streamlit as st
import pandas as pd
import os
import re
from io import BytesIO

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
RATE_FILE = "Single-Personal-Loan- Reducing.xlsx"
SA_MIN, SA_MAX = 25000, 3000000
TENURE_MIN, TENURE_MAX = 2, 5
AGE_MIN, AGE_MAX = 18, 65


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
        col_norm = str(col).strip().lower().replace(" ", "")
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
    age = st.number_input("Enter Age", min_value=AGE_MIN, max_value=AGE_MAX, value=30, step=1)
with col2:
    tenure = st.number_input(
        "Enter Tenure (Years)",
        min_value=TENURE_MIN,
        max_value=TENURE_MAX,
        value=TENURE_MIN,
        step=1,
    )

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
        df_rates, tenure_map = load_rate_table()
        base_rate = get_rate(df_rates, tenure_map, age, tenure)
        premium_excl_gst, gst_amount, premium_incl_gst = compute_premium_breakdown(
            base_rate, sum_assured_manual
        )
        st.success(
            f"✅ {LOAN_TYPE} | {COVER_TYPE} Cover | Age {age} | Tenure {tenure} yrs | "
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
            "- **Age**\n"
            "- **Sum Assured** (or **Loan Outstanding** if blank)\n"
            "- **Tenure** (in years)"
        )
        st.markdown("**Limits**")
        st.markdown(
            f"- Sum Assured: ₹{SA_MIN:,} to ₹{SA_MAX:,}\n"
            f"- Tenure: {TENURE_MIN} to {TENURE_MAX} yrs\n"
            f"- Age: {AGE_MIN} to {AGE_MAX}"
        )
        st.caption("Each row uses its own Sum Assured. Rows outside the limits show an ❌ status.")

uploaded_file = st.file_uploader("Upload Excel File", type=["xlsx"])

if uploaded_file is not None:
    try:
        df = pd.read_excel(uploaded_file)
        df.columns = [str(c).strip() for c in df.columns]

        st.subheader("Uploaded Data Preview")
        st.dataframe(df.head())

        df_rates, tenure_map = load_rate_table()

        name_col = find_column(df, "Name")
        age_col = find_column(df, "Age")
        tenure_col = find_column(df, "Tenure")
        sa_col, lo_col = find_sum_assured_columns(df)

        if not name_col or not age_col or not tenure_col:
            raise ValueError("Excel must contain mandatory columns: Name, Age, and Tenure.")
        if not sa_col and not lo_col:
            raise ValueError("Excel must contain a Sum Assured column (e.g. 'Sum Assured', 'Sum Insured') or, failing that, a 'Loan Outstanding' column.")

        df[age_col] = pd.to_numeric(df[age_col], errors='coerce')
        df[tenure_col] = pd.to_numeric(df[tenure_col], errors='coerce')
        if sa_col:
            df[sa_col] = pd.to_numeric(df[sa_col], errors='coerce')
        if lo_col:
            df[lo_col] = pd.to_numeric(df[lo_col], errors='coerce')

        if df[tenure_col].dropna().median() > 30:
            st.info("ℹ️ Tenure values look like months, so they were converted to years.")
            df[tenure_col] = (df[tenure_col] / 12).round(0).astype('Int64')
        else:
            df[tenure_col] = df[tenure_col].round(0).astype('Int64')

        df[age_col] = df[age_col].round(0).astype('Int64')

        premiums_excl_gst = []
        gst_amounts = []
        premiums_incl_gst = []
        statuses = []
        sa_used_list = []
        for idx, row in df.iterrows():
            try:
                r_age = int(row[age_col]) if pd.notna(row[age_col]) else None
                r_tenure = int(row[tenure_col]) if pd.notna(row[tenure_col]) else None

                r_sa = None
                if sa_col and pd.notna(row[sa_col]):
                    r_sa = float(row[sa_col])
                elif lo_col and pd.notna(row[lo_col]):
                    r_sa = float(row[lo_col])

                if r_sa is None:
                    raise ValueError("Sum Assured / Loan Outstanding value missing")
                if r_age is None or r_age < AGE_MIN or r_age > AGE_MAX:
                    raise ValueError(f"Age must be between {AGE_MIN} and {AGE_MAX}")
                if r_tenure is None or r_tenure < TENURE_MIN or r_tenure > TENURE_MAX:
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

        df["Sum Assured Used"] = sa_used_list
        df["Premium (Excl. GST)"] = premiums_excl_gst
        df[f"GST Amount ({GST_RATE_FIXED:.0f}%)"] = gst_amounts
        df["Premium (Incl. GST)"] = premiums_incl_gst
        df["Status"] = statuses

        display_sa_col = sa_col if sa_col else lo_col
        core_cols = [
            name_col, age_col, tenure_col, display_sa_col, "Sum Assured Used",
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
