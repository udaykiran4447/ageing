"""
Debtors / Creditors FIFO Ageing App
------------------------------------
Upload an Opening Balance + Transactions workbook, pick an "Ageing As On"
date, and get a party-wise FIFO ageing summary + drill-down details, ready
to download as a formatted Excel workbook.

Run with:  streamlit run app.py
"""
import io
from datetime import date, datetime

import pandas as pd
import streamlit as st

import fifo_engine as eng

st.set_page_config(page_title="FIFO Ageing - Debtors & Creditors",
                    page_icon="📊", layout="wide")

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
st.markdown(
    """
    <div style="background-color:#1F3864;padding:18px 24px;border-radius:8px;margin-bottom:18px;">
        <h2 style="color:white;margin:0;">📊 Debtors &amp; Creditors — FIFO Ageing</h2>
        <p style="color:#D6DCE5;margin:4px 0 0 0;">
            Party-wise closing balance and FIFO ageing, computed as on any date you choose.
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Step 1: Template download
# ---------------------------------------------------------------------------
with st.expander("📥 Step 1 — Download the input template", expanded=True):
    st.write(
        "Fill in **Opening Balance** (one row per party) and **Transactions** "
        "(one row per voucher: Sale, Purchase, Receipt, Payment, Credit Note, "
        "Debit Note, Journal etc.) in the template below, then come back and "
        "upload it in Step 2."
    )
    template_bytes = eng.generate_template()
    st.download_button(
        label="⬇️ Download Ageing Input Template.xlsx",
        data=template_bytes,
        file_name="Ageing_Input_Template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ---------------------------------------------------------------------------
# Step 2: Upload filled workbook
# ---------------------------------------------------------------------------
st.markdown("### 📤 Step 2 — Upload your filled workbook")
uploaded = st.file_uploader("Upload the filled Ageing Input Template (.xlsx)", type=["xlsx"])

open_df, txn_df, load_errors = None, None, []
if uploaded is not None:
    open_df, txn_df, load_errors = eng.read_input_workbook(uploaded.read())
    if load_errors:
        for e in load_errors:
            st.error(e)
    else:
        c1, c2 = st.columns(2)
        c1.success(f"Opening Balance rows: {len(open_df)}")
        c2.success(f"Transaction rows: {len(txn_df)}")
        with st.expander("Preview uploaded data"):
            st.write("**Opening Balance (first 20 rows)**")
            st.dataframe(open_df.head(20), use_container_width=True)
            st.write("**Transactions (first 20 rows)**")
            st.dataframe(txn_df.head(20), use_container_width=True)

# ---------------------------------------------------------------------------
# Step 3: Ageing date + bucket settings
# ---------------------------------------------------------------------------
st.markdown("### 🗓️ Step 3 — Choose the ageing date")
col1, col2 = st.columns([1, 2])
with col1:
    as_on_date = st.date_input("Ageing as on date", value=date.today(),
                                format="DD/MM/YYYY")

with col2:
    with st.expander("⚙️ Ageing bucket settings (optional)"):
        st.caption("Default buckets: 0-30, 31-60, 61-90, 91-180, Above 180 days.")
        custom = st.checkbox("Customise bucket cut-offs")
        if custom:
            st.caption("Enter 4 day cut-offs — any order is fine, they'll be sorted automatically.")
            bc1, bc2, bc3, bc4 = st.columns(4)
            r1 = bc1.number_input("Cut-off 1", value=30, min_value=1, key="bucket_cutoff_1")
            r2 = bc2.number_input("Cut-off 2", value=60, min_value=1, key="bucket_cutoff_2")
            r3 = bc3.number_input("Cut-off 3", value=90, min_value=1, key="bucket_cutoff_3")
            r4 = bc4.number_input("Cut-off 4", value=180, min_value=1, key="bucket_cutoff_4")

            raw = [r1, r2, r3, r4]
            edges = sorted(set(raw))
            # If duplicates collapsed the set below 4 distinct values, space them out by 1 day
            # so every bucket still has a strictly positive width.
            while len(edges) < 4:
                edges.append(edges[-1] + 1)
            b1, b2, b3, b4 = edges[:4]

            if raw != [b1, b2, b3, b4]:
                st.info(f"Sorted to: {b1}, {b2}, {b3}, {b4} days (buckets must be increasing).")

            bucket_edges = [b1, b2, b3, b4]
            bucket_labels = [f"0-{b1} Days", f"{b1+1}-{b2} Days",
                              f"{b2+1}-{b3} Days", f"{b3+1}-{b4} Days",
                              f"Above {b4} Days"]
        else:
            bucket_edges = eng.DEFAULT_BUCKET_EDGES
            bucket_labels = eng.DEFAULT_BUCKET_LABELS

# ---------------------------------------------------------------------------
# Step 4: Process
# ---------------------------------------------------------------------------
st.markdown("### ⚡ Step 4 — Run the ageing")
run = st.button("Run FIFO Ageing", type="primary", disabled=(open_df is None or txn_df is None))

if run and open_df is not None and txn_df is not None:
    with st.spinner("Running FIFO netting across all parties..."):
        summary_df, details_df, row_errors = eng.run_fifo_ageing(
            open_df, txn_df, as_on_date, bucket_edges, bucket_labels
        )

    if summary_df.empty:
        st.error("No ageing could be computed. Details below.")
        for e in row_errors:
            st.warning(e)
    else:
        st.success(f"Ageing computed for {len(summary_df)} parties, "
                   f"as on {as_on_date.strftime('%d-%b-%Y')}.")

        total_dr = summary_df.loc[summary_df["Closing Balance"] > 0, "Closing Balance"].sum()
        total_cr = -summary_df.loc[summary_df["Closing Balance"] < 0, "Closing Balance"].sum()
        m1, m2, m3 = st.columns(3)
        m1.metric("Total Debtors (Dr)", f"₹{total_dr:,.2f}")
        m2.metric("Total Creditors (Cr)", f"₹{total_cr:,.2f}")
        m3.metric("Net Balance", f"₹{(total_dr - total_cr):,.2f}")

        st.markdown("#### Party-wise Ageing Summary")
        st.dataframe(summary_df, use_container_width=True, height=420)

        with st.expander("🔍 Ageing details (open lot drill-down)"):
            st.dataframe(details_df, use_container_width=True, height=420)

        if row_errors:
            with st.expander(f"⚠️ {len(row_errors)} row(s) skipped — click to review"):
                for e in row_errors:
                    st.warning(e)

        report_bytes = eng.build_output_workbook(
            summary_df, details_df, row_errors, as_on_date, bucket_labels
        )
        st.download_button(
            label="⬇️ Download Ageing Report.xlsx",
            data=report_bytes,
            file_name=f"Ageing_Report_{as_on_date.strftime('%d%b%Y')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

st.markdown("---")
st.caption(
    "FIFO logic: the oldest open debit/credit is knocked off first by the next "
    "opposite entry, regardless of voucher type — same convention Tally and "
    "most ERPs use for 'on account' bill-wise ageing."
)
