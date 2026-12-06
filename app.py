"""Interactive dashboard for the Sudh Desi catalogue automation."""
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from update_catalogue import HEAD, run
from demo_data import demo_workbooks

st.set_page_config(page_title="Sudh Desi | Catalogue Automation", page_icon="🌱", layout="wide")
st.title("🌱 Sudh Desi")
st.caption("CATALOGUE AUTOMATION  /  Product matching, pricing & inventory")
st.sidebar.header("Input workbooks")
mode = st.sidebar.radio("Data source", ["Upload Excel files", "Try sample data"])
if mode == "Try sample data":
    product, farmer = demo_workbooks()
    st.sidebar.info("Fictional sample records. No company data is included.")
else:
    p = st.sidebar.file_uploader("Product catalogue", type=["xls", "xlsx"], key="product")
    f = st.sidebar.file_uploader("Farmer extract", type=["xls", "xlsx"], key="farmer")
    product = p.getvalue() if p else None
    farmer = f.getvalue() if f else None

signature = (mode, sha256(product).hexdigest() if product else None,
             sha256(farmer).hexdigest() if farmer else None)
if st.session_state.get("signature") != signature:
    st.session_state.pop("result", None)
    st.session_state["signature"] = signature

st.sidebar.caption("Only OOXML Excel workbooks are supported, including XLSX files named .xls. Legacy binary XLS files must be converted first.")
st.sidebar.warning("Use the original catalogue for each delivery batch. Reprocessing an updated catalogue can double-add stock.")
st.info("Sale Price and MRP are overwritten; Delivered Quantity is added to stock. Ambiguous matches remain unchanged. Check unit warnings before importing results.")

if st.sidebar.button("Run catalogue update", type="primary", disabled=not (product and farmer), use_container_width=True):
    st.session_state.pop("result", None)
    try:
        with st.spinner("Matching SKUs and generating Excel reports..."):
            with TemporaryDirectory(prefix="sudh_desi_") as tmp:
                root = Path(tmp)
                catalogue_path = root / "Product Catalogue.xlsx"
                farmer_path = root / "Farmer Extract.xlsx"
                catalogue_path.write_bytes(product)
                farmer_path.write_bytes(farmer)
                out = root / "output"
                audit = run(catalogue_path, farmer_path, out)
                report_path = out / "Matching_Report.xlsx"
                updated_path = out / "Updated_Product.xlsx"
                report_wb = load_workbook(report_path, read_only=True, data_only=True)
                try:
                    summary = dict(report_wb["Summary"].iter_rows(min_row=2, values_only=True))
                finally:
                    report_wb.close()
                st.session_state["result"] = {
                    "audit": audit, "catalogue_count": summary["Catalogue product rows"],
                    "updated": updated_path.read_bytes(), "report": report_path.read_bytes()
                }
    except Exception as exc:
        st.error("Processing failed. Check workbook formats, worksheet names, and column headers.")
        st.caption(f"{type(exc).__name__}: {exc}")

result = st.session_state.get("result")
if result is None:
    st.subheader("Get started")
    st.markdown("Upload both workbooks or choose **Try sample data** in the sidebar, then select **Run catalogue update**.")
    st.stop()

df = pd.DataFrame(result["audit"], columns=HEAD)
statuses = ["Updated", "Unmatched", "Manual review", "Data issue"]
counts = df["Status"].value_counts().reindex(statuses, fill_value=0)
total = len(df)
matched = df.loc[df["Status"] == "Updated"].copy()
a,b,c,d,e = st.columns(5)
a.metric("Catalogue SKUs", result["catalogue_count"])
b.metric("Delivery rows", total)
c.metric("Updated", int(counts["Updated"]))
d.metric("Unmatched", int(counts["Unmatched"]))
e.metric("Review / data issues", int(counts["Manual review"] + counts["Data issue"]))
st.caption(f"Automatic update rate: {counts['Updated']/total:.1%}" if total else "No delivery records found.")

overview, changes, review, audit_tab = st.tabs(["Overview", "Price & stock changes", "Exception review", "Full audit"])
with overview:
    left, right = st.columns(2)
    with left:
        st.subheader("Matching outcomes")
        st.bar_chart(counts.rename("Delivery rows"))
    with right:
        st.subheader("Name similarity scores")
        st.caption("Heuristic similarity, not probability; only confirmed updates shown.")
        if matched.empty:
            st.info("No confirmed updates.")
        else:
            chart = matched.assign(SKU=matched["Farmer product"].astype(str) + " · " + matched["Item code"].astype(str))
            st.bar_chart(chart.set_index("SKU")["Name score"])
    st.subheader("Download results")
    x,y = st.columns(2)
    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    x.download_button("Download updated catalogue", result["updated"], "Updated_Product.xlsx", mime=mime, use_container_width=True)
    y.download_button("Download matching report", result["report"], "Matching_Report.xlsx", mime=mime, use_container_width=True)

with changes:
    st.subheader("Confirmed SKU updates")
    if matched.empty:
        st.info("No changes were applied.")
    else:
        fields = ["Farmer product","Catalogue product","Item code","SKU pack","Old price","New sale price","Old MRP","New MRP","Old stock","Stock added","New stock","Delivery unit","Notes"]
        st.dataframe(matched[fields], hide_index=True, use_container_width=True)
        metric = st.selectbox("Compare before and after", ["Sale price", "MRP", "Stock"])
        columns = {"Sale price": ("Old price","New sale price"), "MRP": ("Old MRP","New MRP"), "Stock": ("Old stock","New stock")}[metric]
        if metric == "Stock":
            st.warning("Stock quantities use the literal delivery values. Units can differ by SKU; do not aggregate them.")
            units = matched["Delivery unit"].dropna().astype(str).unique().tolist()
            if units:
                selected = st.selectbox("Delivery unit", sorted(units))
                chart = matched[matched["Delivery unit"].astype(str) == selected].copy()
            else:
                chart = matched.copy()
        else:
            chart = matched.copy()
        chart["SKU"] = chart["Farmer product"].astype(str) + " · " + chart["Item code"].astype(str)
        values = chart.set_index("SKU")[list(columns)].apply(pd.to_numeric, errors="coerce")
        st.bar_chart(values)

with review:
    st.subheader("Items requiring attention")
    exceptions = df.loc[df["Status"] != "Updated"]
    if exceptions.empty:
        st.success("No unmatched products or review items.")
    else:
        selected = st.multiselect("Exception types", statuses[1:], default=statuses[1:])
        st.dataframe(exceptions.loc[exceptions["Status"].isin(selected), ["Farmer product","Status","Reason","Candidate details","Notes"]], hide_index=True, use_container_width=True)
        st.caption("Review candidates in the report; this dashboard does not override ambiguous matches automatically.")
    st.subheader("Update warnings")
    warnings = matched.loc[matched["Notes"].fillna("").astype(str).str.strip() != ""]
    if warnings.empty:
        st.caption("No notes for confirmed updates.")
    else:
        st.dataframe(warnings[["Farmer product","SKU pack","Delivery unit","Delivered quantity","Pack count","Notes"]], hide_index=True, use_container_width=True)

with audit_tab:
    st.subheader("All processed delivery records")
    query = st.text_input("Search product or item code")
    selection = st.multiselect("Status", statuses, default=statuses, key="audit_status")
    filtered = df.loc[df["Status"].isin(selection)]
    if query:
        search = filtered[["Farmer product","Catalogue product","Item code"]].fillna("").astype(str)
        mask = search.apply(lambda s: s.str.contains(query, case=False, regex=False)).any(axis=1)
        filtered = filtered.loc[mask]
    st.dataframe(filtered, hide_index=True, use_container_width=True)

st.divider()
st.caption("Local/session-only processing. Temporary workbook files are removed after each run; results are retained in the current browser session. Do not upload confidential data to an unapproved hosted instance.")
