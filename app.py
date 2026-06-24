"""
Purchase Analytics - Web App
Upload Excel/CSV → Map columns → Get analytics → Download report
"""
import io
import re
import numpy as np
import pandas as pd
import streamlit as st

try:
    import plotly.express as px
    import plotly.graph_objects as go
    HAS_PLOTLY = True
except ImportError:
    HAS_PLOTLY = False

st.set_page_config(page_title="Purchase Analytics", page_icon="📊", layout="wide")

if "report_buffer" not in st.session_state:
    st.session_state.report_buffer = None
if "report_buffer_cat_unit" not in st.session_state:
    st.session_state.report_buffer_cat_unit = None
if "report_buffer_custom" not in st.session_state:
    st.session_state.report_buffer_custom = None
if "po_deduped" not in st.session_state:
    st.session_state.po_deduped = None
if "deep_impact_chart_data" not in st.session_state:
    st.session_state.deep_impact_chart_data = None
if "report_summary" not in st.session_state:
    st.session_state.report_summary = None
if "last_uploaded_name" not in st.session_state:
    st.session_state.last_uploaded_name = None
if "report_buffer_consumption" not in st.session_state:
    st.session_state.report_buffer_consumption = None
if "report_buffer_fy_comparison" not in st.session_state:
    st.session_state.report_buffer_fy_comparison = None
if "report_buffer_pvc" not in st.session_state:
    st.session_state.report_buffer_pvc = None
if "report_buffer_sensitive_dedup" not in st.session_state:
    st.session_state.report_buffer_sensitive_dedup = None
if "report_buffer_grn_details" not in st.session_state:
    st.session_state.report_buffer_grn_details = None
if "report_buffer_branding_event" not in st.session_state:
    st.session_state.report_buffer_branding_event = None
if "purchase_df" not in st.session_state:
    st.session_state.purchase_df = None
if "purchase_file_label" not in st.session_state:
    st.session_state.purchase_file_label = None
if "patient_df_cache" not in st.session_state:
    st.session_state.patient_df_cache = None
if "patient_cache_name" not in st.session_state:
    st.session_state.patient_cache_name = None
if "consumption_df_cache" not in st.session_state:
    st.session_state.consumption_df_cache = None
if "consumption_cache_name" not in st.session_state:
    st.session_state.consumption_cache_name = None
if "cancelled_df_cache" not in st.session_state:
    st.session_state.cancelled_df_cache = None
if "cancelled_cache_name" not in st.session_state:
    st.session_state.cancelled_cache_name = None
if "item_cat_df_cache" not in st.session_state:
    st.session_state.item_cat_df_cache = None
if "item_cat_cache_name" not in st.session_state:
    st.session_state.item_cat_cache_name = None
if "report_workbook_meta" not in st.session_state:
    st.session_state.report_workbook_meta = None
if "grn_only_df_cache" not in st.session_state:
    st.session_state.grn_only_df_cache = None
if "grn_only_cache_name" not in st.session_state:
    st.session_state.grn_only_cache_name = None
if "report_buffer_grn_only" not in st.session_state:
    st.session_state.report_buffer_grn_only = None
if "grn_only_col_map" not in st.session_state:
    st.session_state.grn_only_col_map = None
if "report_buffer_po_grn_side" not in st.session_state:
    st.session_state.report_buffer_po_grn_side = None
if "budget_po_df_cache" not in st.session_state:
    st.session_state.budget_po_df_cache = None
if "budget_po_cache_name" not in st.session_state:
    st.session_state.budget_po_cache_name = None
if "report_buffer_budget_plan" not in st.session_state:
    st.session_state.report_buffer_budget_plan = None


def _clear_all_uploads_and_reports() -> None:
    """Reset cached dataframes and generated reports (full session refresh for uploads)."""
    st.session_state.purchase_df = None
    st.session_state.purchase_file_label = None
    st.session_state.patient_df_cache = None
    st.session_state.patient_cache_name = None
    st.session_state.consumption_df_cache = None
    st.session_state.consumption_cache_name = None
    st.session_state.cancelled_df_cache = None
    st.session_state.cancelled_cache_name = None
    st.session_state.item_cat_df_cache = None
    st.session_state.item_cat_cache_name = None
    st.session_state.last_uploaded_name = None
    st.session_state.report_buffer = None
    st.session_state.report_buffer_cat_unit = None
    st.session_state.report_buffer_custom = None
    st.session_state.report_buffer_consumption = None
    st.session_state.report_buffer_fy_comparison = None
    st.session_state.report_buffer_pvc = None
    st.session_state.report_buffer_sensitive_dedup = None
    st.session_state.report_buffer_grn_details = None
    st.session_state.report_buffer_branding_event = None
    st.session_state.po_deduped = None
    st.session_state.deep_impact_chart_data = None
    st.session_state.report_summary = None
    st.session_state.report_workbook_meta = None
    st.session_state.grn_only_df_cache = None
    st.session_state.grn_only_cache_name = None
    st.session_state.report_buffer_grn_only = None
    st.session_state.grn_only_col_map = None
    st.session_state.report_buffer_po_grn_side = None
    st.session_state.budget_po_df_cache = None
    st.session_state.budget_po_cache_name = None
    st.session_state.report_buffer_budget_plan = None


st.title("📊 Purchase Analytics")
st.markdown("Upload your purchase data (Excel or CSV), map columns, and download your analytics report.")

with st.sidebar:
    st.markdown("### Session")
    st.caption("If the screen jumps back to “upload”, your file is kept here until you reset.")
    if st.button("Reset all uploads & reports", type="secondary", key="sidebar_reset_all"):
        _clear_all_uploads_and_reports()
        st.rerun()


def load_data(uploaded_file):
    """Load and preprocess uploaded file."""
    try:
        name = uploaded_file.name.lower()
        if name.endswith(".xlsx"):
            file_bytes = uploaded_file.read()
            uploaded_file.seek(0)
            df = pd.read_excel(io.BytesIO(file_bytes), engine="openpyxl", sheet_name=0)
        elif name.endswith(".xls"):
            file_bytes = uploaded_file.read()
            uploaded_file.seek(0)
            try:
                df = pd.read_excel(io.BytesIO(file_bytes), engine="xlrd", sheet_name=0)
            except ImportError:
                df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0)
        else:
            df = pd.read_csv(uploaded_file)
        df.columns = [str(c).strip() for c in df.columns]
        return df, None
    except Exception as e:
        return None, str(e)


def _india_fy_label(dt) -> str:
    """India FY: Apr–Mar, e.g. date in Apr 2025 → FY2025-26."""
    if pd.isna(dt):
        return ""
    d = pd.to_datetime(dt, errors="coerce")
    if pd.isna(d):
        return ""
    y, m = int(d.year), int(d.month)
    if m >= 4:
        return f"FY{y}-{str(y + 1)[-2:]}"
    return f"FY{y - 1}-{str(y)[-2:]}"


def _dedupe_grn_lines_for_value(df: pd.DataFrame):
    """
    Collapse duplicate GRN lines: same PO + GRN + Item + Product code → sum values.
    Rows without GRN number: merge by PO + Item + Product + calendar date.
    Returns (deduped_df, raw_row_count).
    """
    raw_n = len(df)
    if df.empty:
        return df, raw_n
    d = df.copy()
    d["GRN_Number"] = d["GRN_Number"].astype(str).str.strip()
    d["GRN_Number"] = d["GRN_Number"].replace({"nan": "", "None": ""})
    if "Product_Code" not in d.columns:
        d["Product_Code"] = ""
    d["Product_Code"] = d["Product_Code"].astype(str).str.strip()
    if "Subcategory" not in d.columns:
        d["Subcategory"] = ""
    d["Subcategory"] = d["Subcategory"].astype(str).str.strip()

    has_grn = (d["GRN_Number"] != "") & (~d["GRN_Number"].str.lower().isin(["nan", "none"]))
    parts = []

    if has_grn.any():
        g = d[has_grn].groupby(["PO_Number", "GRN_Number", "Item", "Product_Code"], as_index=False).agg(
            GRN_Value=("GRN_Value", "sum"),
            Quantity=("Quantity", "sum"),
            Date=("Date", "max"),
            Unit=("Unit", "first"),
            Category=("Category", "first"),
            Subcategory=("Subcategory", "first"),
            Vendor=("Vendor", "first"),
            PO_Amount=("PO_Amount", "max"),
        )
        parts.append(g)

    if (~has_grn).any():
        ng = d[~has_grn].copy()
        ng["_dkey"] = pd.to_datetime(ng["Date"], errors="coerce").dt.normalize()
        g2 = ng.groupby(["PO_Number", "Item", "Product_Code", "_dkey"], as_index=False).agg(
            GRN_Value=("GRN_Value", "sum"),
            Quantity=("Quantity", "sum"),
            Date=("Date", "max"),
            Unit=("Unit", "first"),
            Category=("Category", "first"),
            Subcategory=("Subcategory", "first"),
            Vendor=("Vendor", "first"),
            PO_Amount=("PO_Amount", "max"),
        )
        g2["GRN_Number"] = ""
        g2 = g2.drop(columns=["_dkey"], errors="ignore")
        parts.append(g2)

    if not parts:
        return d.iloc[:0].copy(), raw_n
    out = pd.concat(parts, ignore_index=True)
    out["YearMonth"] = pd.to_datetime(out["Date"], errors="coerce").dt.to_period("M").astype(str)
    out["FY"] = out["Date"].apply(_india_fy_label)
    return out, raw_n


def prepare_grn_deduped_from_upload(df_raw: pd.DataFrame, col_map: dict):
    """
    Normalize GRN upload columns and return pre-dedup df, de-duplicated lines, raw row count.
    Used by GRN Excel and by main report (merge GRN upload vs PO amount).
    Returns (df, df_dedup, raw_row_count) or (None, None, None) if invalid.
    """
    if df_raw is None or df_raw.empty:
        return None, None, None

    date_col = col_map.get("date")
    item_col = col_map.get("item")
    po_col = col_map.get("po")
    qty_col = col_map.get("qty")
    grn_col = col_map.get("grn_value")
    unit_col = col_map.get("unit")
    cat_col = col_map.get("category")
    subcat_col = col_map.get("subcategory")
    prod_col = col_map.get("product_code")
    po_amt_col = col_map.get("po_amount")
    vendor_col = col_map.get("vendor")
    grn_no_col = col_map.get("grn_no")

    if not date_col or not item_col or not po_col or not grn_col:
        return None, None, None
    for c in [date_col, item_col, po_col, grn_col]:
        if c not in df_raw.columns:
            return None, None, None

    df = df_raw.copy()
    df["Date"] = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
    df["Item"] = df[item_col].astype(str).str.strip()
    df["PO_Number"] = df[po_col].astype(str).str.strip()
    df["GRN_Value"] = pd.to_numeric(df[grn_col], errors="coerce").fillna(0)
    df["Quantity"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0) if qty_col and qty_col in df.columns else 0.0
    df["Unit"] = df[unit_col].astype(str).str.strip() if unit_col and unit_col in df.columns else ""
    df["Category"] = df[cat_col].astype(str).str.strip() if cat_col and cat_col in df.columns else ""
    df["Subcategory"] = df[subcat_col].astype(str).str.strip() if subcat_col and subcat_col in df.columns else ""
    df["Product_Code"] = df[prod_col].astype(str).str.strip() if prod_col and prod_col in df.columns else ""
    df["PO_Amount"] = pd.to_numeric(df[po_amt_col], errors="coerce").fillna(np.nan) if po_amt_col and po_amt_col in df.columns else np.nan
    df["Vendor"] = df[vendor_col].astype(str).str.strip() if vendor_col and vendor_col in df.columns else ""
    if grn_no_col and grn_no_col in df.columns:
        df["GRN_Number"] = df[grn_no_col].astype(str).str.strip()
    else:
        df["GRN_Number"] = ""
    df["YearMonth"] = df["Date"].dt.to_period("M").astype(str)

    df = df[df["PO_Number"] != ""].copy()
    if df.empty:
        return None, None, None

    df_dedup, raw_row_count = _dedupe_grn_lines_for_value(df)
    return df, df_dedup, raw_row_count


def merge_grn_upload_into_po_dedup(po_dedup: pd.DataFrame, grn_df_raw: pd.DataFrame, grn_col_map: dict):
    """
    Merge de-duplicated GRN totals from the separate GRN upload file into PO-level data (by PO #).
    Adds GRN_Value_GRN_Upload and PO_vs_GRN_Upload_Diff (PO amount − GRN upload).
    Returns (po_dedup_updated, grn_dedup_df_or_none).
    """
    _, df_dedup, _ = prepare_grn_deduped_from_upload(grn_df_raw, grn_col_map)
    if df_dedup is None or df_dedup.empty:
        return po_dedup, None
    by_po = df_dedup.groupby("PO_Number", as_index=False).agg(GRN_Value_GRN_Upload=("GRN_Value", "sum"))
    out = po_dedup.merge(by_po, on="PO_Number", how="left")
    out["GRN_Value_GRN_Upload"] = pd.to_numeric(out["GRN_Value_GRN_Upload"], errors="coerce").fillna(0.0).round(2)
    if "PO_Amount" in out.columns:
        base = pd.to_numeric(out["PO_Amount"], errors="coerce")
    else:
        base = pd.to_numeric(out["Amount"], errors="coerce")
    out["PO_vs_GRN_Upload_Diff"] = (base.fillna(0) - out["GRN_Value_GRN_Upload"]).round(2)
    return out, df_dedup


def grn_upload_params_for_main_report():
    """Resolve cached GRN file + column map for merging into the main PO report (session state)."""
    df = st.session_state.get("grn_only_df_cache")
    if df is None or df.empty:
        return None, None
    m = st.session_state.get("grn_only_col_map")
    if m:
        return df, m
    gd = st.session_state.get("go_date")
    gp = st.session_state.get("go_po")
    gi = st.session_state.get("go_item")
    gv = st.session_state.get("go_grn_val")
    if not all([gd, gp, gi, gv]):
        return None, None
    gq = st.session_state.get("go_qty")
    gu = st.session_state.get("go_unit")
    gc = st.session_state.get("go_cat")
    gs = st.session_state.get("go_sub")
    gp2 = st.session_state.get("go_prod")
    gn = st.session_state.get("go_grn_no")
    gpa = st.session_state.get("go_po_amt")
    gv2 = st.session_state.get("go_vendor")
    return df, {
        "date": gd,
        "po": gp,
        "item": gi,
        "grn_value": gv,
        "qty": gq if gq != "(optional)" else None,
        "unit": gu if gu != "(optional)" else None,
        "category": gc if gc != "(optional)" else None,
        "subcategory": gs if gs != "(optional)" else None,
        "product_code": gp2 if gp2 != "(optional)" else None,
        "grn_no": gn if gn != "(optional)" else None,
        "po_amount": gpa if gpa != "(optional)" else None,
        "vendor": gv2 if gv2 != "(optional)" else None,
    }


def _grn_fy_month_unit_po_summary(df_dedup: pd.DataFrame) -> pd.DataFrame:
    """FY × calendar month × Unit: GRN value sum; PO value = sum of max PO amount per PO in each bucket."""
    if df_dedup is None or df_dedup.empty:
        return pd.DataFrame({"Note": ["No rows after de-duplication."]})
    d = df_dedup.copy()
    d["_ym"] = d["YearMonth"].astype(str)
    d = d[(d["FY"].astype(str).str.strip() != "") & (d["_ym"].str.strip() != "") & (d["_ym"] != "nan")]
    if d.empty:
        return pd.DataFrame({"Note": ["Need valid dates for FY and month (YearMonth)."]})
    has_unit = (d["Unit"].astype(str).str.strip() != "").any()
    if not has_unit:
        return pd.DataFrame({"Note": ["Map **Unit** for month-wise unit-wise FY summary."]})
    sub = d[(d["Unit"].astype(str).str.strip() != "")]
    has_po = "PO_Amount" in sub.columns and sub["PO_Amount"].notna().any()
    rows = []
    for (fy, ym, unit), g in sub.groupby(["FY", "_ym", "Unit"], sort=False):
        grn_v = float(pd.to_numeric(g["GRN_Value"], errors="coerce").fillna(0).sum())
        if has_po:
            po_v = float(
                pd.to_numeric(g.groupby("PO_Number")["PO_Amount"].max(), errors="coerce").fillna(0).sum()
            )
        else:
            po_v = np.nan
        rows.append({
            "FY": fy,
            "Month": ym,
            "Unit": unit,
            "GRN_Value (₹)": round(grn_v, 2),
            "PO_Value (₹)": round(po_v, 2) if has_po else "",
        })
    out = pd.DataFrame(rows)
    out = out.sort_values(["FY", "Month", "Unit"]).reset_index(drop=True)
    out.insert(0, "S.No", range(1, len(out) + 1))
    return out


def build_po_grn_side_by_side_excel(df_raw: pd.DataFrame, col_map: dict):
    """
    Workbook: PO vs GRN side by side — By_PO_Number (reconciliation by PO) and By_Product_Code (SKU grain).
    PO amount uses max per PO within grain to avoid line duplication.
    """
    _, df_dedup, _ = prepare_grn_deduped_from_upload(df_raw, col_map)
    if df_dedup is None or df_dedup.empty:
        return None

    has_po = "PO_Amount" in df_dedup.columns and df_dedup["PO_Amount"].notna().any()

    by_po = df_dedup.groupby("PO_Number", as_index=False).agg(
        GRN_Value=("GRN_Value", "sum"),
        PO_Amount=("PO_Amount", "max"),
        Unit=("Unit", "first"),
        FY=("FY", "first"),
        Item=("Item", "first"),
    )
    if has_po:
        by_po["PO_Amount"] = pd.to_numeric(by_po["PO_Amount"], errors="coerce")
        by_po["Difference_PO_minus_GRN (₹)"] = (by_po["PO_Amount"].fillna(0) - by_po["GRN_Value"]).round(2)
    else:
        by_po["PO_Amount"] = np.nan
        by_po["Difference_PO_minus_GRN (₹)"] = ""
    by_po = by_po.rename(columns={"PO_Amount": "PO_Value (₹)", "GRN_Value": "GRN_Value (₹)"})
    by_po = by_po.sort_values("PO_Number").reset_index(drop=True)
    by_po.insert(0, "S.No", range(1, len(by_po) + 1))

    if (df_dedup["Product_Code"].astype(str).str.strip() != "").any():
        sub = df_dedup[df_dedup["Product_Code"].astype(str).str.strip() != ""].copy()
        tmp = sub.groupby(["Product_Code", "PO_Number"], as_index=False).agg(
            GRN_Value=("GRN_Value", "sum"),
            PO_Amount=("PO_Amount", "max"),
        )
        tmp["PO_Amount"] = pd.to_numeric(tmp["PO_Amount"], errors="coerce")
        by_pc = tmp.groupby("Product_Code", as_index=False).agg(
            GRN_Value=("GRN_Value", "sum"),
            PO_Value=("PO_Amount", "sum"),
            Distinct_POs=("PO_Number", "nunique"),
        )
        it = sub.groupby("Product_Code")["Item"].first()
        by_pc["Item"] = by_pc["Product_Code"].map(it).fillna("")
        by_pc["Difference_PO_minus_GRN (₹)"] = (by_pc["PO_Value"].fillna(0) - by_pc["GRN_Value"]).round(2)
        by_pc["GRN_Value"] = by_pc["GRN_Value"].round(2)
        by_pc["PO_Value"] = by_pc["PO_Value"].round(2)
        by_pc = by_pc.rename(columns={"GRN_Value": "GRN_Value (₹)", "PO_Value": "PO_Value (₹)"})
        by_pc = by_pc[
            ["Product_Code", "Item", "PO_Value (₹)", "GRN_Value (₹)", "Difference_PO_minus_GRN (₹)", "Distinct_POs"]
        ].sort_values("GRN_Value (₹)", ascending=False)
        by_pc.insert(0, "S.No", range(1, len(by_pc) + 1))
    else:
        by_pc = pd.DataFrame({
            "Note": ["Map **Product code** in the GRN file for the product-code sheet; PO # sheet is still available."],
        })

    notes = pd.DataFrame({
        "Topic": [
            "By_PO_Number",
            "By_Product_Code",
            "PO amounts",
        ],
        "Detail": [
            "One row per PO: GRN is summed from all GRN lines; PO value is a single amount per PO (max of PO amount on file). Best for matching procurement to receipts.",
            "One row per product code: GRN summed; PO value is sum of PO amounts at (product × PO) grain. If one PO spans many products, PO totals can appear on multiple product rows.",
            "Map **PO amount** on the GRN file for PO_Value columns; otherwise they stay blank.",
        ],
    })

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        by_po.to_excel(writer, sheet_name="By_PO_Number", index=False)
        safe_pc = "By_Product_Code"[:31]
        by_pc.to_excel(writer, sheet_name=safe_pc, index=False)
        notes.to_excel(writer, sheet_name="Notes", index=False)
        for name in ("By_PO_Number", safe_pc, "Notes"):
            ws = writer.sheets[name]
            ws.set_column(0, 20, 16)
    buffer.seek(0)
    return buffer.getvalue()


def build_grn_details_excel(
    df_raw: pd.DataFrame,
    col_map: dict,
    cancelled_df: pd.DataFrame = None,
    cancelled_col_map: dict = None,
) -> bytes:
    """GRN workbook: duplicate-free GRN values, India FY, unit/category/item/subcategory, PO vs GRN gap."""
    po_amt_col = col_map.get("po_amount")

    df, df_dedup, raw_row_count = prepare_grn_deduped_from_upload(df_raw, col_map)
    if df is None or df_dedup is None:
        return None

    dedup_rule = pd.DataFrame({
        "Rule": [
            "De-duplication: same PO + GRN number + Item + Product code → one line (GRN value & qty summed).",
            "If GRN number is blank: lines merged by PO + Item + Product code + GRN date (calendar day).",
            "Summaries use de-duplicated GRN totals; PO vs GRN gap uses the same so pending is not inflated by duplicates.",
            f"Raw rows in file: {raw_row_count} | Logical GRN lines after de-dupe: {len(df_dedup)}",
        ]
    })

    def _agg_block(dd: pd.DataFrame, gcols: list, name: str):
        if dd.empty or not gcols:
            return pd.DataFrame({"Note": [f"No data for {name}."]})
        if gcols[0] not in dd.columns:
            return pd.DataFrame({"Note": [f"Missing column for {name}."]})
        sub = dd[dd[gcols[0]].astype(str).str.strip() != ""]
        if sub.empty:
            return pd.DataFrame({"Note": [f"No non-empty {gcols[0]} for {name}."]})
        out = sub.groupby(gcols, as_index=False).agg(
            Total_GRN_Value=("GRN_Value", "sum"),
            Total_Qty=("Quantity", "sum"),
            PO_Count=("PO_Number", "nunique"),
            GRN_Logical_Lines=("PO_Number", "size"),
        ).sort_values("Total_GRN_Value", ascending=False)
        out["Total_GRN_Value"] = out["Total_GRN_Value"].round(2)
        out.insert(0, "S.No", range(1, len(out) + 1))
        return out

    details_cols = [
        "FY", "Date", "YearMonth", "PO_Number", "GRN_Number", "Product_Code", "Item",
        "Unit", "Category", "Subcategory", "Quantity", "GRN_Value", "PO_Amount", "Vendor",
    ]
    details_cols = [c for c in details_cols if c in df_dedup.columns]
    grn_lines_deduped = df_dedup[details_cols].sort_values(
        ["FY", "Date", "PO_Number", "Item"], ascending=[True, True, True, True]
    ).copy()
    grn_lines_deduped.insert(0, "S.No", range(1, len(grn_lines_deduped) + 1))

    raw_details = df.copy()
    raw_details["FY"] = raw_details["Date"].apply(_india_fy_label)
    rcols = [
        "FY", "Date", "PO_Number", "GRN_Number", "Product_Code", "Item", "Unit", "Category",
        "Subcategory", "Quantity", "GRN_Value", "PO_Amount", "Vendor", "YearMonth",
    ]
    rcols = [c for c in rcols if c in raw_details.columns]
    grn_all_raw_lines = raw_details[rcols].sort_values(["Date", "PO_Number"]).copy()
    grn_all_raw_lines.insert(0, "S.No", range(1, len(grn_all_raw_lines) + 1))

    unit_wise = _agg_block(df_dedup, ["Unit"], "unit") if (df_dedup["Unit"].astype(str).str.strip() != "").any() else pd.DataFrame({"Note": ["Map Unit column."]})
    cat_wise = _agg_block(df_dedup, ["Category"], "category") if (df_dedup["Category"].astype(str).str.strip() != "").any() else pd.DataFrame({"Note": ["Map Category column."]})
    item_wise = _agg_block(df_dedup, ["Item"], "item")
    sub_wise = (
        _agg_block(df_dedup, ["Subcategory"], "subcategory")
        if "Subcategory" in df_dedup.columns and (df_dedup["Subcategory"].astype(str).str.strip() != "").any()
        else pd.DataFrame({"Note": ["Map Subcategory for subcategory-wise GRN."]})
    )
    item_unit = (
        _agg_block(df_dedup, ["Item", "Unit"], "item-unit")
        if (df_dedup["Unit"].astype(str).str.strip() != "").any()
        else item_wise
    )

    fy_unit = (
        _agg_block(df_dedup, ["FY", "Unit"], "FY-Unit")
        if (df_dedup["Unit"].astype(str).str.strip() != "").any()
        else pd.DataFrame({"Note": ["FY × Unit needs Unit."]})
    )
    fy_cat = (
        _agg_block(df_dedup, ["FY", "Category"], "FY-Category")
        if (df_dedup["Category"].astype(str).str.strip() != "").any()
        else pd.DataFrame({"Note": ["FY × Category needs Category."]})
    )
    fy_item = _agg_block(df_dedup, ["FY", "Item"], "FY-Item")
    fy_sub = (
        _agg_block(df_dedup, ["FY", "Subcategory"], "FY-Subcategory")
        if "Subcategory" in df_dedup.columns and (df_dedup["Subcategory"].astype(str).str.strip() != "").any()
        else pd.DataFrame({"Note": ["FY × Subcategory needs Subcategory."]})
    )

    month = df_dedup[df_dedup["YearMonth"].notna()].groupby("YearMonth", as_index=False).agg(
        Total_GRN_Value=("GRN_Value", "sum"),
        Total_Qty=("Quantity", "sum"),
        PO_Count=("PO_Number", "nunique"),
    ).sort_values("YearMonth")
    month["Total_GRN_Value"] = month["Total_GRN_Value"].round(2)
    month.insert(0, "S.No", range(1, len(month) + 1))

    fy_only = df_dedup[df_dedup["FY"].astype(str).str.strip() != ""].groupby("FY", as_index=False).agg(
        Total_GRN_Value=("GRN_Value", "sum"),
        Total_Qty=("Quantity", "sum"),
        PO_Count=("PO_Number", "nunique"),
    ).sort_values("FY")
    fy_only["Total_GRN_Value"] = fy_only["Total_GRN_Value"].round(2)
    fy_only.insert(0, "S.No", range(1, len(fy_only) + 1))

    grn_total_overview = pd.DataFrame({
        "Metric": [
            "Total GRN Value (₹, de-duplicated)",
            "Total Quantity (de-duplicated)",
            "Distinct POs (in GRN file)",
            "Distinct GRN numbers (non-blank)",
            "India FYs covered",
            "Logical GRN lines (after de-dupe) / raw rows",
        ],
        "Value": [
            round(float(df_dedup["GRN_Value"].sum()), 2),
            round(float(df_dedup["Quantity"].sum()), 2),
            int(df_dedup["PO_Number"].nunique()),
            int(df_dedup.loc[df_dedup["GRN_Number"].astype(str).str.strip() != "", "GRN_Number"].nunique()),
            int(df_dedup["FY"].replace("", np.nan).nunique()),
            f"{len(df_dedup):,} / {raw_row_count:,}",
        ],
    })

    sub_uf = df_dedup[
        (df_dedup["Unit"].astype(str).str.strip() != "")
        & (df_dedup["FY"].astype(str).str.strip() != "")
    ]
    if not sub_uf.empty:
        pivot_uf = sub_uf.pivot_table(index="Unit", columns="FY", values="GRN_Value", aggfunc="sum", fill_value=0).round(2)
        fy_order = sorted(pivot_uf.columns.astype(str))
        pivot_uf = pivot_uf.reindex(columns=fy_order)
        pivot_uf["Row Total (₹)"] = pivot_uf.sum(axis=1).round(2)
        pivot_uf = pivot_uf.reset_index().sort_values("Row Total (₹)", ascending=False)
        tot = {c: round(float(sub_uf[sub_uf["FY"].astype(str) == str(c)]["GRN_Value"].sum()), 2) for c in fy_order}
        tot["Unit"] = "— GRAND TOTAL —"
        tot["Row Total (₹)"] = round(float(sub_uf["GRN_Value"].sum()), 2)
        pivot_uf = pd.concat([pivot_uf, pd.DataFrame([tot])], ignore_index=True)
        pivot_uf.insert(0, "S.No", range(1, len(pivot_uf) + 1))
        grn_unit_fy_matrix = pivot_uf
    else:
        grn_unit_fy_matrix = pd.DataFrame({
            "Note": ["Map **Unit** and ensure **Date** is valid so India FY is computed (Unit × FY matrix)."],
        })

    fy_month_unit_po = _grn_fy_month_unit_po_summary(df_dedup)

    grn_summary = pd.DataFrame({
        "Metric": [
            "Total GRN Value (de-duplicated)",
            "Total Quantity (de-duplicated)",
            "Unique PO Count",
            "Unique GRN numbers (non-blank)",
            "Unique Item count",
            "Unique Unit count",
            "India FYs covered",
            "Raw import rows",
            "De-duplicated logical GRN lines",
        ],
        "Value": [
            float(df_dedup["GRN_Value"].sum()),
            float(df_dedup["Quantity"].sum()),
            int(df_dedup["PO_Number"].nunique()),
            int(df_dedup.loc[df_dedup["GRN_Number"].astype(str).str.strip() != "", "GRN_Number"].nunique()),
            int(df_dedup["Item"].nunique()),
            int(df_dedup[df_dedup["Unit"].astype(str).str.strip() != ""]["Unit"].nunique()) if "Unit" in df_dedup.columns else 0,
            int(df_dedup["FY"].replace("", np.nan).nunique()),
            raw_row_count,
            len(df_dedup),
        ],
    })

    if po_amt_col and po_amt_col in df_raw.columns:
        pending = df_dedup.groupby("PO_Number", as_index=False).agg(
            PO_Amount=("PO_Amount", "max"),
            GRN_Received=("GRN_Value", "sum"),
            Unit=("Unit", "first"),
            Category=("Category", "first"),
            FY=("FY", "first"),
            Last_GRN_Date=("Date", "max"),
        )
        pending["PO_Amount"] = pd.to_numeric(pending["PO_Amount"], errors="coerce")
        pending["GRN_Pending"] = (pending["PO_Amount"] - pending["GRN_Received"]).clip(lower=0).round(2)
        pending["Gap_Pct_of_PO"] = np.where(
            pending["PO_Amount"] > 0,
            (pending["GRN_Pending"] / pending["PO_Amount"] * 100).round(2),
            np.nan,
        )
        pending["GRN_Status"] = np.where(
            pending["PO_Amount"].isna(), "PO Amount unknown",
            np.where(
                pending["GRN_Pending"] <= 0, "Completed",
                np.where(pending["GRN_Received"] <= 0, "No GRN yet", "Pending receipt"),
            ),
        )

        if cancelled_df is not None and cancelled_col_map and not cancelled_df.empty:
            c_po = cancelled_col_map.get("po")
            c_st = cancelled_col_map.get("status")
            if c_po and c_po in cancelled_df.columns:
                cdf = cancelled_df.copy()
                cdf["PO_Number"] = cdf[c_po].astype(str).str.strip()
                if c_st and c_st in cdf.columns:
                    s_up = cdf[c_st].fillna("").astype(str).str.upper()
                    cdf["Cancel_Status"] = np.where(
                        s_up.str.contains("CANCEL"), "Fully Cancelled",
                        np.where(s_up.str.contains("AUTH|PARTIAL|SHORT"), "Short Close", ""),
                    )
                    cdf = cdf[cdf["Cancel_Status"] != ""]
                    if not cdf.empty:
                        status_map = cdf.drop_duplicates("PO_Number").set_index("PO_Number")["Cancel_Status"]
                        pending["GRN_Status"] = pending["PO_Number"].map(status_map).fillna(pending["GRN_Status"])

        pending_all = pending.copy()
        pending_open = pending[pending["GRN_Pending"] > 0].sort_values("GRN_Pending", ascending=False)
        pending_open["Last_GRN_Date"] = pd.to_datetime(pending_open["Last_GRN_Date"], errors="coerce").dt.strftime("%Y-%m-%d")
        pending_open.insert(0, "S.No", range(1, len(pending_open) + 1))

        fy_gap = pending_all.groupby("FY", as_index=False).agg(
            PO_Amount_Total=("PO_Amount", "sum"),
            GRN_Received_Total=("GRN_Received", "sum"),
        )
        fy_gap["Pending_Total"] = (fy_gap["PO_Amount_Total"] - fy_gap["GRN_Received_Total"]).clip(lower=0).round(2)
        fy_gap = fy_gap[fy_gap["FY"].astype(str).str.strip() != ""]
        fy_gap.insert(0, "S.No", range(1, len(fy_gap) + 1))

        status_map_all = pending_all.set_index("PO_Number")["GRN_Status"]
        grn_lines_deduped["PO_GRN_Status"] = grn_lines_deduped["PO_Number"].map(status_map_all).fillna("")
    else:
        pending_open = pd.DataFrame({"Note": ["Map PO Amount to compute PO vs GRN gap (not yet received)."]})
        fy_gap = pd.DataFrame({"Note": ["Map PO Amount for FY-wise gap."]})
        grn_lines_deduped["PO_GRN_Status"] = "NA (PO Amount not mapped)"

    sheets = {
        "GRN_Total_Overview": grn_total_overview,
        "GRN_Unit_x_FY_Matrix": grn_unit_fy_matrix,
        "GRN_FY_Month_Unit_Summary": fy_month_unit_po,
        "Dedup_Rule": dedup_rule,
        "GRN_Lines_Deduped": grn_lines_deduped,
        "GRN_Raw_All_Lines": grn_all_raw_lines,
        "GRN_Summary": grn_summary,
        "GRN_Unit_Wise": unit_wise,
        "GRN_Category_Wise": cat_wise,
        "GRN_Item_Wise": item_wise,
        "GRN_Subcategory_Wise": sub_wise,
        "GRN_Item_Unit_Wise": item_unit,
        "GRN_FY_Only": fy_only,
        "GRN_FY_Unit": fy_unit,
        "GRN_FY_Category": fy_cat,
        "GRN_FY_Item": fy_item,
        "GRN_FY_Subcategory": fy_sub,
        "GRN_Month_Wise": month,
        "PO_vs_GRN_Pending": pending_open,
        "PO_vs_GRN_Gap_by_FY": fy_gap,
    }

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        for sheet_name, sdf in sheets.items():
            safe = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            sdf.to_excel(writer, sheet_name=safe, index=False)
            ws = writer.sheets[safe]
            for i, c in enumerate(sdf.columns):
                try:
                    w = min(45, max(12, sdf[c].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def _fy_month_position(series: pd.Series) -> pd.Series:
    """Indian FY month index: Apr=1 ... Mar=12."""
    d = pd.to_datetime(series, errors="coerce")
    return ((d.dt.month - 4) % 12) + 1


def _fy_quarter_label(pos: pd.Series) -> pd.Series:
    return np.select(
        [pos.isin([1, 2, 3]), pos.isin([4, 5, 6]), pos.isin([7, 8, 9]), pos.isin([10, 11, 12])],
        ["Q1 (Apr-Jun)", "Q2 (Jul-Sep)", "Q3 (Oct-Dec)", "Q4 (Jan-Mar)"],
        default="",
    )


def build_budget_planner_outputs(df_raw: pd.DataFrame, col_map: dict):
    """Build budget tables and timeline with Apr->Mar price hike logic and AMC cap."""
    if df_raw is None or df_raw.empty:
        return None

    req = ["date", "category", "subcategory", "item", "qty", "unit"]
    for k in req:
        c = col_map.get(k)
        if not c or c not in df_raw.columns:
            return None
    amt_col = col_map.get("amount")
    rate_col = col_map.get("unit_price")
    if (not amt_col or amt_col not in df_raw.columns) and (not rate_col or rate_col not in df_raw.columns):
        return None

    d = df_raw.copy()
    d["Date"] = pd.to_datetime(d[col_map["date"]], errors="coerce", dayfirst=True)
    d["Category"] = d[col_map["category"]].astype(str).str.strip()
    d["Subcategory"] = d[col_map["subcategory"]].astype(str).str.strip()
    d["Item"] = d[col_map["item"]].astype(str).str.strip()
    d["Unit"] = d[col_map["unit"]].astype(str).str.strip()
    d["Qty"] = pd.to_numeric(d[col_map["qty"]], errors="coerce").fillna(0.0)
    d["Amount"] = pd.to_numeric(d[amt_col], errors="coerce").fillna(0.0) if amt_col and amt_col in d.columns else np.nan
    d["Mapped_Unit_Price"] = pd.to_numeric(d[rate_col], errors="coerce") if rate_col and rate_col in d.columns else np.nan
    d = d[(d["Date"].notna()) & (d["Item"] != "") & (d["Qty"] > 0)].copy()
    if d.empty:
        return None

    d["FY"] = d["Date"].apply(_india_fy_label)
    d["FY_Month_Pos"] = _fy_month_position(d["Date"]).astype("Int64")
    d["FY_Month"] = d["FY_Month_Pos"].map({1: "Apr", 2: "May", 3: "Jun", 4: "Jul", 5: "Aug", 6: "Sep", 7: "Oct", 8: "Nov", 9: "Dec", 10: "Jan", 11: "Feb", 12: "Mar"})
    d["Half_Year"] = np.where(d["FY_Month_Pos"].isin([1, 2, 3, 4, 5, 6]), "H1 (Apr-Sep)", "H2 (Oct-Mar)")
    d["Quarter"] = _fy_quarter_label(d["FY_Month_Pos"])
    d["Raw_Price"] = np.where(
        d["Mapped_Unit_Price"].notna(),
        d["Mapped_Unit_Price"],
        np.where(d["Qty"] > 0, d["Amount"] / d["Qty"], np.nan),
    )

    amc_mask = (
        d["Category"].str.upper().str.contains(r"AMC|MAINT", na=False)
        | d["Subcategory"].str.upper().str.contains(r"AMC|MAINT", na=False)
        | d["Item"].str.upper().str.contains(r"AMC|MAINTENANCE", na=False)
    )
    d["Is_AMC_Maint"] = np.where(amc_mask, "Yes", "No")
    base_price = d.sort_values("Date").groupby(["Category", "Subcategory", "Item", "Unit"], dropna=False)["Raw_Price"].transform("first")
    amc_cap_price = base_price * 1.04
    d["Applied_Price"] = np.where(amc_mask, np.minimum(d["Raw_Price"], amc_cap_price), d["Raw_Price"])
    d["Applied_Amount"] = np.where(
        d["Amount"].notna(),
        d["Amount"],
        (d["Applied_Price"] * d["Qty"]),
    )
    d["Applied_Amount"] = pd.to_numeric(d["Applied_Amount"], errors="coerce").fillna(0.0)

    po_col = col_map.get("po_number")
    d["PO_Number"] = d[po_col].astype(str).str.strip() if po_col and po_col in d.columns else ""
    d["YearMonth"] = d["Date"].dt.to_period("M").astype(str)

    item_event_cols = ["FY", "Category", "Subcategory", "Item"]
    if po_col and po_col in d.columns:
        item_events = d[item_event_cols + ["PO_Number"]].copy()
        item_events = item_events[item_events["PO_Number"] != ""]
        item_freq = item_events.drop_duplicates(item_event_cols + ["PO_Number"]).groupby(item_event_cols, as_index=False).agg(
            Procured_Times_Unique=("PO_Number", "nunique")
        )
    else:
        item_freq = d[item_event_cols + ["YearMonth"]].drop_duplicates().groupby(item_event_cols, as_index=False).agg(
            Procured_Times_Unique=("YearMonth", "nunique")
        )

    item_freq_summary = item_freq.groupby(["FY", "Category", "Subcategory"], as_index=False).agg(
        Unique_Item_Count=("Item", "nunique"),
        Total_Item_Procurement_Events=("Procured_Times_Unique", "sum"),
        Avg_Procurement_Frequency_Per_Item=("Procured_Times_Unique", "mean"),
    )
    item_freq_summary["Avg_Procurement_Frequency_Per_Item"] = item_freq_summary["Avg_Procurement_Frequency_Per_Item"].round(2)

    gcols = ["FY", "Category", "Subcategory", "FY_Month_Pos", "FY_Month", "Half_Year", "Quarter", "Is_AMC_Maint"]
    mon = d.groupby(gcols, as_index=False).agg(Qty=("Qty", "sum"), Amount=("Applied_Amount", "sum"))
    mon["Avg_Price"] = np.where(mon["Qty"] > 0, mon["Amount"] / mon["Qty"], np.nan)

    mon = mon.sort_values(["FY", "Category", "Subcategory", "FY_Month_Pos"]).copy()
    mon["Prev_Month_Price"] = mon.groupby(["FY", "Category", "Subcategory"], dropna=False)["Avg_Price"].shift(1)
    mon["Month_Hike_%"] = np.where(
        mon["Prev_Month_Price"] > 0,
        ((mon["Avg_Price"] - mon["Prev_Month_Price"]) / mon["Prev_Month_Price"] * 100).round(2),
        np.nan,
    )
    mon["Baseline_Price"] = mon.groupby(["FY", "Category", "Subcategory"], dropna=False)["Avg_Price"].transform("first")
    mon["Hike_vs_Baseline_%"] = np.where(
        mon["Baseline_Price"] > 0,
        ((mon["Avg_Price"] - mon["Baseline_Price"]) / mon["Baseline_Price"] * 100).round(2),
        np.nan,
    )
    mon["Logic_Applied"] = np.where(
        mon["Is_AMC_Maint"] == "Yes",
        "AMC/Maintenance capped at max +4% vs baseline price",
        "Actual monthly weighted price applied",
    )

    base_dims = ["FY", "Category", "Subcategory", "Is_AMC_Maint"]
    annual = mon.groupby(base_dims, as_index=False).agg(Annual_Qty=("Qty", "sum"), Annual_Amount=("Amount", "sum"))
    annual["Annual_Avg_Price"] = np.where(annual["Annual_Qty"] > 0, annual["Annual_Amount"] / annual["Annual_Qty"], np.nan)
    annual = annual.merge(item_freq_summary, on=["FY", "Category", "Subcategory"], how="left")

    half = mon.groupby(base_dims + ["Half_Year"], as_index=False).agg(Half_Qty=("Qty", "sum"), Half_Amount=("Amount", "sum"))
    half["Half_Avg_Price"] = np.where(half["Half_Qty"] > 0, half["Half_Amount"] / half["Half_Qty"], np.nan)

    qtr = mon.groupby(base_dims + ["Quarter"], as_index=False).agg(Quarter_Qty=("Qty", "sum"), Quarter_Amount=("Amount", "sum"))
    qtr["Quarter_Avg_Price"] = np.where(qtr["Quarter_Qty"] > 0, qtr["Quarter_Amount"] / qtr["Quarter_Qty"], np.nan)

    month = mon.groupby(base_dims + ["FY_Month_Pos", "FY_Month"], as_index=False).agg(Month_Qty=("Qty", "sum"), Month_Amount=("Amount", "sum"))
    month["Month_Avg_Price"] = np.where(month["Month_Qty"] > 0, month["Month_Amount"] / month["Month_Qty"], np.nan)
    month = month.sort_values(["FY", "Category", "Subcategory", "FY_Month_Pos"]).reset_index(drop=True)

    trend = mon.sort_values(["FY", "Category", "Subcategory", "FY_Month_Pos"]).copy()
    trend_first = trend.groupby(["FY", "Category", "Subcategory"], as_index=False).first()
    trend_last = trend.groupby(["FY", "Category", "Subcategory"], as_index=False).last()
    proj = trend_first[["FY", "Category", "Subcategory", "Avg_Price", "Is_AMC_Maint"]].rename(columns={"Avg_Price": "Start_Price"})
    proj = proj.merge(
        trend_last[["FY", "Category", "Subcategory", "Avg_Price"]],
        on=["FY", "Category", "Subcategory"],
        how="left",
    ).rename(columns={"Avg_Price": "End_Price"})
    proj = proj.merge(
        annual[["FY", "Category", "Subcategory", "Annual_Amount", "Annual_Qty", "Unique_Item_Count", "Total_Item_Procurement_Events", "Avg_Procurement_Frequency_Per_Item"]].drop_duplicates(),
        on=["FY", "Category", "Subcategory"],
        how="left",
    )
    proj["Observed_Trend_%"] = np.where(
        proj["Start_Price"] > 0,
        ((proj["End_Price"] - proj["Start_Price"]) / proj["Start_Price"] * 100).round(2),
        0.0,
    )
    proj["Applied_Projection_%"] = np.where(
        proj["Is_AMC_Maint"] == "Yes",
        np.minimum(4.0, np.maximum(0.0, proj["Observed_Trend_%"])),
        np.maximum(0.0, proj["Observed_Trend_%"]),
    )
    proj["Projected_Next_FY_Budget"] = (proj["Annual_Amount"] * (1 + proj["Applied_Projection_%"] / 100.0)).round(2)
    proj["Projection_Logic"] = np.where(
        proj["Is_AMC_Maint"] == "Yes",
        "AMC/Maint capped at max +4%",
        "Applied observed Apr-Mar trend",
    )
    projected_budget = proj[
        [
            "FY",
            "Category",
            "Subcategory",
            "Unique_Item_Count",
            "Total_Item_Procurement_Events",
            "Avg_Procurement_Frequency_Per_Item",
            "Annual_Amount",
            "Observed_Trend_%",
            "Applied_Projection_%",
            "Projected_Next_FY_Budget",
            "Projection_Logic",
        ]
    ].copy()
    projected_budget = projected_budget.sort_values(["FY", "Projected_Next_FY_Budget"], ascending=[True, False]).reset_index(drop=True)

    return {
        "Projected_Budget_Summary": projected_budget,
        "Budget_Annual_Cat_Subcat": annual,
        "Budget_Half_Yearly_Cat_Subcat": half,
        "Budget_Quarterly_Cat_Subcat": qtr,
        "Budget_Monthly_Cat_Subcat": month,
        "Price_Hike_Timeline_Cat_Subcat": mon,
        "Item_Procurement_Frequency": item_freq.sort_values(["FY", "Category", "Subcategory", "Procured_Times_Unique"], ascending=[True, True, True, False]).reset_index(drop=True),
    }


def build_budget_planner_excel(df_raw: pd.DataFrame, col_map: dict):
    outputs = build_budget_planner_outputs(df_raw, col_map)
    if not outputs:
        return None
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        for sheet, sdf in outputs.items():
            safe = re.sub(r'[\\/*?:\[\]]', "", sheet)[:31]
            sdf.to_excel(writer, sheet_name=safe, index=False)
            ws = writer.sheets[safe]
            for i, c in enumerate(sdf.columns):
                try:
                    w = min(50, max(12, int(sdf[c].astype(str).str.len().max()) + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


# ---------- STANDALONE GRN EXCEL (separate file — no main purchase upload required) ----------
with st.expander("📦 GRN-only Excel — upload a separate GRN file & download Excel reports", expanded=False):
    st.markdown(
        "Use this when **GRN data lives in its own file**. Map columns below, then generate the same "
        "**duplicate-free, FY-wise, unit/category/item/subcategory** workbook as the GRN section — "
        "**independent** of the main purchase upload above."
    )
    st.caption(
        "When a GRN file is cached and columns are mapped (or saved via **Generate GRN Excel**), "
        "**Generate Report** merges GRN totals by PO # into **Raw_Data_PO_Deduped** (all lines; PO amount once per PO) "
        "and **Master Summary** (PO amount vs GRN upload and difference)."
    )
    grn_only_uploader = st.file_uploader(
        "Upload GRN Excel or CSV (first sheet is read)",
        type=["xlsx", "xls", "csv"],
        key="grn_only_upload",
        help="Columns should include at least Date, PO, Item, and GRN value.",
    )
    grn_only_df = None
    grn_only_read_err = None
    if grn_only_uploader is not None:
        grn_only_df, grn_only_read_err = load_data(grn_only_uploader)
        if grn_only_df is not None and grn_only_read_err is None:
            st.session_state.grn_only_df_cache = grn_only_df.copy()
            st.session_state.grn_only_cache_name = grn_only_uploader.name
    elif st.session_state.grn_only_df_cache is not None:
        grn_only_df = st.session_state.grn_only_df_cache
        grn_only_read_err = None
        st.caption(f"**Cached GRN file:** `{st.session_state.grn_only_cache_name}` — upload a new file to replace.")

    if grn_only_read_err:
        st.warning(f"Could not read GRN file: {grn_only_read_err}")

    if grn_only_df is not None and not grn_only_df.empty:
        _gcols = list(grn_only_df.columns)
        _fmt = lambda x: "(not selected)" if x == "" else ("(skip)" if x == "(optional)" else x)
        st.subheader("Map columns in your GRN file")
        c1, c2 = st.columns(2)
        with c1:
            go_date = st.selectbox("Date *", options=[""] + _gcols, key="go_date", format_func=_fmt)
            go_po = st.selectbox("PO Number *", options=[""] + _gcols, key="go_po", format_func=_fmt)
            go_item = st.selectbox("Item *", options=[""] + _gcols, key="go_item", format_func=_fmt)
            go_grn_val = st.selectbox("GRN value *", options=[""] + _gcols, key="go_grn_val", format_func=_fmt)
            go_qty = st.selectbox("Quantity", options=["(optional)"] + _gcols, key="go_qty", format_func=_fmt)
        with c2:
            go_unit = st.selectbox("Unit / Branch", options=["(optional)"] + _gcols, key="go_unit", format_func=_fmt)
            go_cat = st.selectbox("Category", options=["(optional)"] + _gcols, key="go_cat", format_func=_fmt)
            go_sub = st.selectbox("Subcategory", options=["(optional)"] + _gcols, key="go_sub", format_func=_fmt)
            go_prod = st.selectbox("Product code", options=["(optional)"] + _gcols, key="go_prod", format_func=_fmt)
            go_grn_no = st.selectbox("GRN number", options=["(optional)"] + _gcols, key="go_grn_no", format_func=_fmt)
            go_po_amt = st.selectbox("PO amount (for pending vs GRN gap)", options=["(optional)"] + _gcols, key="go_po_amt", format_func=_fmt)
            go_vendor = st.selectbox("Vendor", options=["(optional)"] + _gcols, key="go_vendor", format_func=_fmt)

        if st.button("Generate GRN Excel from this file", type="primary", key="go_generate"):
            if not (go_date and go_po and go_item and go_grn_val):
                st.warning("Select **Date**, **PO Number**, **Item**, and **GRN value**.")
            else:
                go_map = {
                    "date": go_date,
                    "po": go_po,
                    "item": go_item,
                    "grn_value": go_grn_val,
                    "qty": go_qty if go_qty != "(optional)" else None,
                    "unit": go_unit if go_unit != "(optional)" else None,
                    "category": go_cat if go_cat != "(optional)" else None,
                    "subcategory": go_sub if go_sub != "(optional)" else None,
                    "product_code": go_prod if go_prod != "(optional)" else None,
                    "grn_no": go_grn_no if go_grn_no != "(optional)" else None,
                    "po_amount": go_po_amt if go_po_amt != "(optional)" else None,
                    "vendor": go_vendor if go_vendor != "(optional)" else None,
                }
                with st.spinner("Building GRN duplicate-free / FY workbook..."):
                    _gbuf = build_grn_details_excel(
                        df_raw=grn_only_df,
                        col_map=go_map,
                        cancelled_df=None,
                        cancelled_col_map=None,
                    )
                if _gbuf:
                    st.session_state.report_buffer_grn_only = _gbuf
                    st.session_state.grn_only_col_map = go_map
                    st.success("GRN workbook ready. Download below.")
                    st.rerun()
                else:
                    st.error("Could not build workbook. Check column mapping and that rows have valid PO and GRN values.")

        if st.session_state.report_buffer_grn_only is not None:
            st.download_button(
                label="Download GRN-only Excel (duplicate-free & FY)",
                data=st.session_state.report_buffer_grn_only,
                file_name="grn_only_duplicate_free_fy_workbook.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key="dl_grn_only_standalone",
            )
    elif grn_only_df is not None and grn_only_df.empty:
        st.info("The uploaded file has no rows.")

with st.expander("📑 PO vs GRN — side by side (by PO # & product code)", expanded=False):
    st.markdown(
        "Download a dedicated workbook with **PO value and GRN value next to each other**. "
        "**By PO number** is the primary view for procurement reconciliation (one PO, one PO amount vs summed GRN). "
        "**By product code** adds SKU-level totals (useful when the same PO spans many items)."
    )
    st.caption(
        "Uses the **same cached GRN file and column mapping** as **📦 GRN-only Excel** above. "
        "Map **PO amount** on the GRN file for PO_Value columns. The full GRN workbook also includes "
        "**GRN_FY_Month_Unit_Summary** (FY, Month, Unit, GRN and PO values)."
    )
    _sb_df, _sb_map = grn_upload_params_for_main_report()
    if _sb_df is not None and not _sb_df.empty and _sb_map:
        if st.button("Generate PO vs GRN side-by-side Excel", type="primary", key="gen_po_grn_side_by_side"):
            with st.spinner("Building PO vs GRN workbook..."):
                _sbbuf = build_po_grn_side_by_side_excel(_sb_df, _sb_map)
            if _sbbuf:
                st.session_state.report_buffer_po_grn_side = _sbbuf
                st.success("Workbook ready — download below.")
                st.rerun()
            else:
                st.error("Could not build workbook. Check GRN column mapping and data.")
        if st.session_state.report_buffer_po_grn_side is not None:
            st.download_button(
                label="Download PO vs GRN side-by-side Excel",
                data=st.session_state.report_buffer_po_grn_side,
                file_name="po_vs_grn_side_by_side.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key="dl_po_grn_side_by_side",
            )
    else:
        st.info(
            "Upload a GRN file in **📦 GRN-only Excel** above and map **Date, PO, Item, GRN value** "
            "(or click **Generate GRN Excel** once to save the mapping)."
        )

with st.expander("🧮 Budget Planner — separate PO upload (Category/Subcategory/Item/Unit)", expanded=False):
    st.markdown(
        "Upload a dedicated PO file and prepare budget by **Category → Subcategory → Item → Unit** with "
        "**clean Category/Subcategory summaries** (Annual, Half-Yearly, Quarterly, and Month-wise)."
    )
    st.caption(
        "Price timeline follows India FY (**Apr to Mar**). For AMC/Maintenance rows, applied price is capped at "
        "maximum **+4%** over baseline item price. Item is used for unique procurement frequency only."
    )

    budget_uploader = st.file_uploader(
        "Upload PO file for Budget Planner",
        type=["xlsx", "xls", "csv"],
        key="budget_po_upload",
        help="Separate PO input for budgeting logic and Apr-Mar price hike timeline.",
    )
    budget_df = None
    if budget_uploader is not None:
        budget_df, budget_err = load_data(budget_uploader)
        if budget_err:
            st.warning(f"Could not read budget PO file: {budget_err}")
        elif budget_df is not None and not budget_df.empty:
            st.session_state.budget_po_df_cache = budget_df.copy()
            st.session_state.budget_po_cache_name = budget_uploader.name
    elif st.session_state.budget_po_df_cache is not None:
        budget_df = st.session_state.budget_po_df_cache
        st.info(f"Using cached budget PO file: `{st.session_state.budget_po_cache_name}`")

    if budget_df is not None and not budget_df.empty:
        bcols = list(budget_df.columns)
        b1, b2 = st.columns(2)
        with b1:
            bp_date = st.selectbox("Date *", options=[""] + bcols, key="bp_date", format_func=lambda x: "(required)" if x == "" else x)
            bp_category = st.selectbox("Category *", options=[""] + bcols, key="bp_category", format_func=lambda x: "(required)" if x == "" else x)
            bp_subcat = st.selectbox("Subcategory *", options=[""] + bcols, key="bp_subcategory", format_func=lambda x: "(required)" if x == "" else x)
            bp_item = st.selectbox("Item *", options=[""] + bcols, key="bp_item", format_func=lambda x: "(required)" if x == "" else x)
        with b2:
            bp_unit = st.selectbox("Unit / Branch *", options=[""] + bcols, key="bp_unit", format_func=lambda x: "(required)" if x == "" else x)
            bp_qty = st.selectbox("Quantity *", options=[""] + bcols, key="bp_qty", format_func=lambda x: "(required)" if x == "" else x)
            bp_amt = st.selectbox("Amount / PO Value", options=["(optional)"] + bcols, key="bp_amt", format_func=lambda x: "(optional)" if x == "(optional)" else x)
            bp_rate = st.selectbox("Unit Price / Rate", options=["(optional)"] + bcols, key="bp_rate", format_func=lambda x: "(optional)" if x == "(optional)" else x)
            bp_po = st.selectbox("PO Number (recommended for unique no-duplicate procurement count)", options=["(optional)"] + bcols, key="bp_po", format_func=lambda x: "(optional)" if x == "(optional)" else x)

        has_amount_or_rate = (bp_amt != "(optional)") or (bp_rate != "(optional)")
        if all([bp_date, bp_category, bp_subcat, bp_item, bp_unit, bp_qty]) and has_amount_or_rate:
            bp_map = {
                "date": bp_date,
                "category": bp_category,
                "subcategory": bp_subcat,
                "item": bp_item,
                "unit": bp_unit,
                "qty": bp_qty,
                "amount": bp_amt if bp_amt != "(optional)" else None,
                "unit_price": bp_rate if bp_rate != "(optional)" else None,
                "po_number": bp_po if bp_po != "(optional)" else None,
            }

            if st.button("Generate Budget Planner", type="primary", key="gen_budget_planner"):
                with st.spinner("Building budget planner (Apr-Mar timeline + AMC rule)..."):
                    bbuf = build_budget_planner_excel(budget_df, bp_map)
                if bbuf:
                    st.session_state.report_buffer_budget_plan = bbuf
                    st.success("Budget planner workbook ready.")
                    st.rerun()
                else:
                    st.warning("Could not build budget planner. Check mapping and quantity/amount/rate values.")

            bpreview = build_budget_planner_outputs(budget_df, bp_map)
            if bpreview:
                st.markdown("**Preview (Clean projected budget + cat/subcat timeline)**")
                p1, p2 = st.columns(2)
                with p1:
                    st.dataframe(bpreview["Projected_Budget_Summary"].head(30), use_container_width=True)
                with p2:
                    st.dataframe(
                        bpreview["Price_Hike_Timeline_Cat_Subcat"][
                            ["FY", "Category", "Subcategory", "FY_Month", "Avg_Price", "Month_Hike_%", "Hike_vs_Baseline_%", "Logic_Applied"]
                        ].head(30),
                        use_container_width=True,
                    )

            if st.session_state.report_buffer_budget_plan is not None:
                st.download_button(
                    label="Download Budget Planner Excel",
                    data=st.session_state.report_buffer_budget_plan,
                    file_name="budget_planner_apr_mar.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key="dl_budget_planner",
                )
        else:
            st.info("Map all required fields and select at least one of Amount or Unit Price.")

st.divider()

# ---------- FILE UPLOAD (session-backed so mapping is not lost if the widget clears) ----------
fu1, fu2 = st.columns([5, 1])
with fu1:
    uploaded_file = st.file_uploader(
        "Upload your purchase file (Excel or CSV)",
        type=["xlsx", "xls", "csv"],
        key="purchase_main_upload",
        help="After the first load, data stays in session if the browser refreshes the widget—upload again to replace.",
    )
with fu2:
    st.write("")
    if st.button("Clear purchase\n& reports", key="btn_clear_purchase_only"):
        _clear_all_uploads_and_reports()
        st.rerun()

df_raw = None
err = None
if uploaded_file is not None:
    df_raw, err = load_data(uploaded_file)
    if df_raw is not None and err is None:
        st.session_state.purchase_df = df_raw.copy()
        st.session_state.purchase_file_label = uploaded_file.name
elif st.session_state.purchase_df is not None:
    df_raw = st.session_state.purchase_df
    err = None
    st.info(
        f"**Active purchase file:** `{st.session_state.purchase_file_label}` — "
        f"{len(df_raw):,} rows in session. Upload a new file above to replace, or use sidebar **Reset all**."
    )
else:
    st.info("👆 Upload an Excel or CSV file to get started.")
    st.stop()

if err:
    st.error(f"Could not read file: {err}")
    st.stop()

_purchase_key = str(st.session_state.purchase_file_label or "")
if st.session_state.last_uploaded_name != _purchase_key:
    st.session_state.last_uploaded_name = _purchase_key
    st.session_state.report_buffer = None
    st.session_state.report_buffer_cat_unit = None
    st.session_state.report_buffer_custom = None
    st.session_state.report_buffer_consumption = None
    st.session_state.report_buffer_fy_comparison = None
    st.session_state.report_buffer_pvc = None
    st.session_state.report_buffer_sensitive_dedup = None
    st.session_state.report_buffer_grn_details = None
    st.session_state.report_buffer_branding_event = None
    st.session_state.po_deduped = None
    st.session_state.deep_impact_chart_data = None
    st.session_state.report_summary = None
    st.session_state.report_workbook_meta = None

# ---------- CONSUMPTION DETAILS (optional - store-wise item consumption) ----------
consumption_file = st.file_uploader(
    "Consumption details from stores (optional): Item-wise consumption by store/location",
    type=["xlsx", "xls", "csv"],
    key="consumption_file",
    help="Upload store-wise consumption data: Store, Item, Quantity. Optional: Month, Value.",
)
consumption_raw = None
consumption_columns = []
consumption_col_map = None
if consumption_file:
    consumption_raw, cerr = load_data(consumption_file)
    if cerr:
        st.warning(f"Could not read consumption file: {cerr}")
    elif consumption_raw is not None and not consumption_raw.empty:
        st.session_state.consumption_df_cache = consumption_raw.copy()
        st.session_state.consumption_cache_name = consumption_file.name
        consumption_columns = list(consumption_raw.columns)
elif st.session_state.consumption_df_cache is not None:
    consumption_raw = st.session_state.consumption_df_cache
    consumption_columns = list(consumption_raw.columns)

if consumption_raw is not None and consumption_columns:
    with st.expander("Map consumption columns (Store, Item, Quantity)", expanded=True):
        cons_store_col = st.selectbox("Store / Unit / Location", options=[""] + consumption_columns, key="cons_store", format_func=lambda x: "(not selected)" if x == "" else x)
        cons_item_col = st.selectbox("Item / Product", options=[""] + consumption_columns, key="cons_item", format_func=lambda x: "(not selected)" if x == "" else x)
        cons_qty_col = st.selectbox("Quantity consumed", options=[""] + consumption_columns, key="cons_qty", format_func=lambda x: "(not selected)" if x == "" else x)
        cons_month_col = st.selectbox("Month/Period (optional)", options=["(optional)"] + consumption_columns, key="cons_month", format_func=lambda x: "(skip)" if x == "(optional)" else x)
        cons_value_col = st.selectbox("Value/Amount (optional)", options=["(optional)"] + consumption_columns, key="cons_value", format_func=lambda x: "(skip)" if x == "(optional)" else x)
        cons_dept_col = st.selectbox(
            "Department (optional)",
            options=["(optional)"] + consumption_columns,
            key="cons_dept",
            format_func=lambda x: "(skip)" if x == "(optional)" else x,
            help="For AMC/Subscription vs inventory sheet: unit- and department-wise consumption.",
        )
        if cons_store_col and cons_item_col and cons_qty_col:
            consumption_col_map = {
                "store": cons_store_col,
                "item": cons_item_col,
                "qty": cons_qty_col,
                "month": cons_month_col if cons_month_col != "(optional)" else None,
                "value": cons_value_col if cons_value_col != "(optional)" else None,
                "department": cons_dept_col if cons_dept_col != "(optional)" else None,
            }
            st.markdown("---")
            if st.button("Generate Consumption Report", type="primary", key="gen_consumption"):
                with st.spinner("Building consumption report..."):
                    buf = build_consumption_store_excel(consumption_raw, consumption_col_map)
                if buf:
                    st.session_state.report_buffer_consumption = buf
                    st.success("Consumption report ready! Download below.")
                    st.rerun()
                else:
                    st.warning("No valid data found. Check column mapping and ensure Store, Item, Quantity have values.")
            if st.session_state.report_buffer_consumption is not None:
                st.download_button(
                    label="Download Consumption Report (Excel)",
                    data=st.session_state.report_buffer_consumption,
                    file_name="consumption_store_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_consumption",
                    type="primary",
                )

# ---------- PATIENT DATA (optional) ----------
patient_file = st.file_uploader(
    "Patient data (optional): IP & OP unit-wise, month-wise",
    type=["xlsx", "xls", "csv"],
    key="patient_file",
    help="Upload for spend vs patient volume impact (Medical Stationery, Housekeeping etc.)",
)
patient_raw = None
patient_columns = []
if patient_file:
    patient_raw, perr = load_data(patient_file)
    if perr:
        st.warning(f"Could not read patient file: {perr}")
    elif patient_raw is not None and not patient_raw.empty:
        st.session_state.patient_df_cache = patient_raw.copy()
        st.session_state.patient_cache_name = patient_file.name
        patient_columns = list(patient_raw.columns)
elif st.session_state.patient_df_cache is not None:
    patient_raw = st.session_state.patient_df_cache
    patient_columns = list(patient_raw.columns)

# ---------- CANCELLED PO DATA (optional) ----------
cancelled_file = st.file_uploader(
    "Cancelled PO details (optional): exclude from main analysis, show in separate sheet",
    type=["xlsx", "xls", "csv"],
    key="cancelled_file",
    help="Upload PO numbers with Status (cancelled / authorised). Cancelled = fully cancelled; Authorised = partial GRN done.",
)
cancelled_raw = None
cancelled_columns = []
cancelled_col_map = None
if cancelled_file:
    cancelled_raw, cerr = load_data(cancelled_file)
    if cerr:
        st.warning(f"Could not read cancelled PO file: {cerr}")
    elif cancelled_raw is not None and not cancelled_raw.empty:
        st.session_state.cancelled_df_cache = cancelled_raw.copy()
        st.session_state.cancelled_cache_name = cancelled_file.name
        cancelled_columns = list(cancelled_raw.columns)
elif st.session_state.cancelled_df_cache is not None:
    cancelled_raw = st.session_state.cancelled_df_cache
    cancelled_columns = list(cancelled_raw.columns)

# Cancelled PO column mapping (when cancelled file uploaded)
if cancelled_raw is not None and cancelled_columns:
    with st.expander("Map cancelled PO columns (required to exclude from main analysis)", expanded=True):
        cancelled_po_col = st.selectbox(
            "PO Number column",
            options=[""] + cancelled_columns,
            key="cancelled_po_col",
            format_func=lambda x: "(not selected)" if x == "" else x,
            help="Column containing PO numbers to exclude from main report",
        )
        cancelled_status_col = st.selectbox(
            "Status column",
            options=[""] + cancelled_columns,
            key="cancelled_status_col",
            format_func=lambda x: "(not selected)" if x == "" else x,
            help="Column with Cancelled / Authorised (partial GRN done)",
        )
        if cancelled_po_col:
            cancelled_col_map = {"po": cancelled_po_col, "status": cancelled_status_col if cancelled_status_col else None}

# ---------- ITEM CATEGORY SHEET (optional - map Item → Category for MIS/purchase data) ----------
item_category_file = st.file_uploader(
    "Item Category sheet (optional): Master mapping of Item → Category for MIS/main data",
    type=["xlsx", "xls", "csv"],
    key="item_category_file",
    help="Upload Item-Category lookup. Items in MIS will get categories from this sheet.",
)
item_category_raw = None
item_category_columns = []
item_category_map = None
item_category_apply_mode = "fill_missing"
if item_category_file:
    item_category_raw, icerr = load_data(item_category_file)
    if icerr:
        st.warning(f"Could not read Item Category file: {icerr}")
    elif item_category_raw is not None and not item_category_raw.empty:
        st.session_state.item_cat_df_cache = item_category_raw.copy()
        st.session_state.item_cat_cache_name = item_category_file.name
        item_category_columns = list(item_category_raw.columns)
elif st.session_state.item_cat_df_cache is not None:
    item_category_raw = st.session_state.item_cat_df_cache
    item_category_columns = list(item_category_raw.columns)

if item_category_raw is not None and item_category_columns:
    with st.expander("Map Item Category columns (Item → Category for MIS)", expanded=True):
        ic_item_col = st.selectbox("Item / Product column", options=[""] + item_category_columns, key="ic_item", format_func=lambda x: "(not selected)" if x == "" else x)
        ic_category_col = st.selectbox("Category column", options=[""] + item_category_columns, key="ic_cat", format_func=lambda x: "(not selected)" if x == "" else x)
        item_category_apply_mode = st.radio(
            "Apply to MIS data:",
            options=["fill_missing", "replace_all"],
            format_func=lambda x: "Fill missing only (keep existing categories where present)" if x == "fill_missing" else "Replace all (use Item Category sheet as source of truth)",
            key="ic_apply_mode",
            help="Fill missing: only assign category where MIS has no category. Replace all: overwrite with Item Category sheet.",
        )
        if ic_item_col and ic_category_col:
            # Build dict: Item (stripped, lowercase for matching) -> Category
            ic_df = item_category_raw[[ic_item_col, ic_category_col]].dropna(how="all")
            ic_df[ic_item_col] = ic_df[ic_item_col].astype(str).str.strip()
            ic_df[ic_category_col] = ic_df[ic_category_col].astype(str).str.strip()
            ic_df = ic_df[(ic_df[ic_item_col] != "") & (ic_df[ic_category_col] != "")]
            # Use lowercase keys for case-insensitive matching between Item Category sheet and MIS
            item_category_map = dict(zip(ic_df[ic_item_col].str.lower(), ic_df[ic_category_col]))
            st.caption(f"Loaded {len(item_category_map)} Item → Category mappings (case-insensitive match).")

columns = list(df_raw.columns)
if len(columns) == 0:
    st.error("File has no columns. Check your file format.")
    st.stop()

# ---------- COLUMN MAPPING (flexible) ----------
st.subheader("Map your columns")
st.caption(
    "Required: Date, Item, Vendor, Quantity, GRN Value, **PO Number**. Optional: Unit (branch), Product code — for price variation by item, code, and branch."
)

col1, col2, col3, col4 = st.columns(4)

with col1:
    date_col = st.selectbox("Date column", options=[""] + columns, format_func=lambda x: "(not selected)" if x == "" else x)
    item_col = st.selectbox("Item / Product column", options=[""] + columns, format_func=lambda x: "(not selected)" if x == "" else x)
    product_code_col = st.selectbox(
        "Product / Item code (optional)",
        options=["(optional)"] + columns,
        format_func=lambda x: "(skip)" if x == "(optional)" else x,
        help="Material code, SKU, etc. Used for price variation by item + code + branch (Unit).",
    )
    vendor_col = st.selectbox("Vendor column", options=[""] + columns, format_func=lambda x: "(not selected)" if x == "" else x)

with col2:
    qty_col = st.selectbox("Quantity column", options=[""] + columns, format_func=lambda x: "(not selected)" if x == "" else x)
    grn_value_col = st.selectbox("GRN Value column", options=[""] + columns, format_func=lambda x: "(not selected)" if x == "" else x)
    grn_no_col = st.selectbox("GRN No (optional)", options=["(optional)"] + columns, format_func=lambda x: "(skip)" if x == "(optional)" else x, help="GRN / Goods Receipt Note number for tracking")
    po_col = st.selectbox("PO Number column", options=[""] + columns, format_func=lambda x: "(not selected)" if x == "" else x)

with col3:
    unit_col = st.selectbox("Unit / Branch (optional)", options=["(optional)"] + columns, format_func=lambda x: "(skip)" if x == "(optional)" else x, help="Hospital unit or branch (HTC, MLK, SEC, SMJ). Used for unit-wise reports and price variation by branch.")
    po_wo_col = st.selectbox("PO/WO - Order Type (optional)", options=["(optional)"] + columns, format_func=lambda x: "(skip)" if x == "(optional)" else x, help="Map for PO vs WO counts & values. With Unit, gives 'PO WO Unit Wise' sheet.")
    po_amount_col = st.selectbox("PO Amount (optional)", options=["(optional)"] + columns, format_func=lambda x: "(skip)" if x == "(optional)" else x)
    invoice_date_col = st.selectbox("Invoice Date (optional)", options=["(optional)"] + columns, format_func=lambda x: "(skip)" if x == "(optional)" else x, help="Map for Regularisation report: invoice received before PO date")
    category_col = st.selectbox("Category (optional)", options=["(optional)"] + columns, format_func=lambda x: "(skip)" if x == "(optional)" else x, help="Map for Category-wise Unit-wise, Master Summary, and other category-based sheets (IT & CCTV, Medical Stationary, etc.)")
    category_rename = st.text_input(
        "Category rename/merge (optional)",
        value="Tpt Maint & Rentals=Vehicle & Transport, Tpt Maint=Vehicle & Transport",
        placeholder="OldName=NewName, Another=Vehicle & Transport",
        help="Merge or rename categories e.g. 'Tpt Maint & Rentals' → 'Vehicle & Transport' so it appears in reports.",
        key="cat_rename",
    )
    rate_col = st.selectbox("Unit price / Rate (optional)", options=["(optional)"] + columns, format_func=lambda x: "(skip)" if x == "(optional)" else x)
    contract_col = st.selectbox("Rate contract type (optional)", options=["(optional)"] + columns, format_func=lambda x: "(skip)" if x == "(optional)" else x)
    subcategory_col = st.selectbox(
        "Subcategory (optional)",
        options=["(optional)"] + columns,
        format_func=lambda x: "(skip)" if x == "(optional)" else x,
        help="e.g. mark rows as 'Central purchase' for hub procurement; used with Central procurement expander below.",
        key="subcat_col",
    )

with col4:
    high_value = st.number_input("High-value threshold (Amount ≥)", value=100000.0, min_value=0.0, step=10000.0)
    amount_per_po = st.radio(
        "Amount & Quantity when multiple GRNs per PO:",
        ["First (full PO value & qty repeated on each GRN row)", "Sum (each GRN row has partial receipt qty & value)"],
        index=0,
        help="First: take Amount, Quantity, and GRN Value from the first row only (no double-counting). Sum: add partial qty and values across GRN lines.",
    )

with st.expander("Central procurement (optional)", expanded=False):
    st.markdown(
        "Identify **hub / central purchases** (one location buying for all branches). "
        "Rows are tagged when **Subcategory** or **Category** contains the keywords below, or when **Unit** matches the central buying unit. "
        "The main report adds **Central Procurement** sheets and **tentative branch allocation** using consumption (if uploaded) or branch proxies."
    )
    central_purchase_keywords = st.text_input(
        "Central purchase keywords (comma-separated)",
        value="Central Purchase,central procurement",
        key="central_kw",
        help="Case-insensitive match on Subcategory and Category.",
    )
    central_buying_unit = st.text_input(
        "Central buying unit code (optional)",
        value="",
        key="central_unit",
        help="If POs are booked under one unit (e.g. CORP, HQ), enter that code.",
    )
    central_cons_store_to_unit = st.text_input(
        "Consumption Store → Unit mapping (for tentative allocation)",
        value="HitechCity=HTC, Secunderabad=SEC, Malakpet=MLK, Somajiguda=SMJ",
        key="central_cons_map",
        help="Maps consumption file store names to purchase Unit codes. Used when allocating central spend by branch from consumption data.",
    )

# Patient data mapping (when uploaded)
patient_col_map = None
patient_unit_mapping = ""
if patient_raw is not None and patient_columns:
    with st.expander("Map patient data columns (Month, Unit, IP, OP)", expanded=True):
        pcol1, pcol2 = st.columns(2)
        with pcol1:
            patient_month_col = st.selectbox("Month", options=[""] + patient_columns, key="pm", format_func=lambda x: "(skip)" if x == "" else x, help="e.g. MONTH column with 1/4/2025 or 2025-04")
            patient_unit_col = st.selectbox("Unit / Location", options=[""] + patient_columns, key="pu", format_func=lambda x: "(skip)" if x == "" else x, help="e.g. LOCATION with HitechCity, Secunderabad")
        with pcol2:
            patient_ip_col = st.selectbox("IP Admissions", options=[""] + patient_columns, key="pip", format_func=lambda x: "(skip)" if x == "" else x, help="e.g. NO_OF_ADMISSIONS")
            patient_op_col = st.selectbox("OP Consultations", options=[""] + patient_columns, key="pop", format_func=lambda x: "(skip)" if x == "" else x, help="e.g. NO_OF_CONSULTATIONS")
        patient_unit_mapping = st.text_input(
            "Location to Unit mapping (optional)",
            value="HitechCity=HTC, Secunderabad=SEC, Malakpet=MLK, Somajiguda=SMJ",
            help="Map patient Location names to purchase Unit codes. Format: LocationName=UnitCode, ..."
        )
        st.markdown(
            "**Category impact vs footfall** — Pick **MIS categories** from your purchase file (multi-select), "
            "or add **extra keywords** (comma-separated) for substring matching. Direct rules are applied first, then indirect; "
            "unlisted categories are **indirect** for that stream. **% columns** in reports = share of spend counted as direct for IP / OP (100 = full, 0 = none, partial for **General**-style keywords)."
        )
        patient_cat_options = []
        patient_exclude_opts = ["(None)"]
        _cat_series = None
        if category_col and category_col != "(optional)" and category_col in df_raw.columns:
            _cat_series = df_raw[category_col].dropna().astype(str).str.strip()
            if category_rename:
                for part in str(category_rename).split(","):
                    part = part.strip()
                    if "=" in part:
                        old_name, new_name = part.split("=", 1)
                        old_name, new_name = old_name.strip(), new_name.strip()
                        if old_name:
                            _cat_series = _cat_series.replace(old_name, new_name, regex=False)
            patient_cat_options = sorted([c for c in _cat_series.unique() if c])
            patient_exclude_opts += patient_cat_options.copy()
        else:
            st.caption("Map **Category** in purchase columns to enable category multi-selects; use keyword fields only until then.")

        def _defaults_from_opts(opts: list, *candidates: str) -> list:
            return [x for x in candidates if x in opts]

        ip_dir_def = _defaults_from_opts(
            patient_cat_options,
            "Linen", "Housekeeping", "Food and Beverages", "Medical Furniture", "General",
        )
        ip_ind_def = _defaults_from_opts(patient_cat_options, "IT & CCTV", "IT", "CCTV", "Subscription", "Vehicle & Transport", "Vehicle", "Civil")
        op_dir_def = _defaults_from_opts(
            patient_cat_options,
            "Medical Stationery", "Medical Furniture", "Housekeeping", "General",
        )
        op_ind_def = _defaults_from_opts(patient_cat_options, "IT & CCTV", "IT", "CCTV", "Subscription", "Vehicle & Transport", "Vehicle", "Civil")

        pm1, pm2 = st.columns(2)
        with pm1:
            ip_direct_ms = st.multiselect(
                "IP — Direct impact categories",
                options=patient_cat_options,
                default=ip_dir_def,
                key="ip_direct_ms",
                help="Inpatient-linked spend (linen, F&B, etc.). Merged with extra keywords below.",
            )
            ip_direct_extra = st.text_input(
                "IP Direct — extra keywords (comma, substring match)",
                value="",
                key="ip_direct_extra",
            )
            ip_indirect_ms = st.multiselect(
                "IP — Indirect impact categories",
                options=patient_cat_options,
                default=ip_ind_def,
                key="ip_indirect_ms",
                help="Checked after direct list. Substring match on category text.",
            )
            ip_indirect_extra = st.text_input("IP Indirect — extra keywords (comma)", value="", key="ip_indirect_extra")
        with pm2:
            op_direct_ms = st.multiselect(
                "OP — Direct impact categories",
                options=patient_cat_options,
                default=op_dir_def,
                key="op_direct_ms",
                help="Outpatient-linked spend (e.g. stationery).",
            )
            op_direct_extra = st.text_input(
                "OP Direct — extra keywords (comma, substring match)",
                value="",
                key="op_direct_extra",
            )
            op_indirect_ms = st.multiselect(
                "OP — Indirect impact categories",
                options=patient_cat_options,
                default=op_ind_def,
                key="op_indirect_ms",
            )
            op_indirect_extra = st.text_input("OP Indirect — extra keywords (comma)", value="", key="op_indirect_extra")
        general_direct_pct = st.number_input(
            "When a **direct** keyword contains **general** — % of that category spend counted as IP/OP direct (0–100)",
            value=50,
            min_value=0,
            max_value=100,
            key="gen_direct_pct",
        )
        patient_exclude_category = st.selectbox(
            "Exclude category from patient analysis",
            options=patient_exclude_opts,
            help="Optionally exclude one category (e.g. Vehicle & Transport) from Patient Spend, Direct vs Indirect.",
            key="patient_exclude_cat",
        )
        if patient_exclude_category == "(None)":
            patient_exclude_category = None
        if patient_month_col and patient_unit_col and (patient_ip_col or patient_op_col):
            def _merge_kw(ms: list, extra: str) -> list:
                part_a = [str(x).strip() for x in (ms or []) if str(x).strip()]
                part_b = [c.strip() for c in (extra or "").split(",") if c.strip()]
                return list(dict.fromkeys(part_a + part_b))

            ip_direct_list = _merge_kw(ip_direct_ms, ip_direct_extra)
            ip_indirect_list = _merge_kw(ip_indirect_ms, ip_indirect_extra)
            op_direct_list = _merge_kw(op_direct_ms, op_direct_extra)
            op_indirect_list = _merge_kw(op_indirect_ms, op_indirect_extra)
            legacy_direct = list(dict.fromkeys([x for x in ip_direct_list + op_direct_list if x]))
            patient_col_map = {
                "month": patient_month_col,
                "unit": patient_unit_col,
                "ip": patient_ip_col if patient_ip_col else None,
                "op": patient_op_col if patient_op_col else None,
                "unit_mapping": patient_unit_mapping.strip() or None,
                "ip_direct_categories": ip_direct_list,
                "ip_indirect_categories": ip_indirect_list,
                "op_direct_categories": op_direct_list,
                "op_indirect_categories": op_indirect_list,
                "direct_categories": legacy_direct,
                "general_direct_pct": int(general_direct_pct),
                "exclude_category": patient_exclude_category,
            }

# ---------- ON-SCREEN SETUP SUMMARY ----------
_att_lines = []
if st.session_state.get("consumption_df_cache") is not None:
    _att_lines.append(("Consumption (stores)", st.session_state.get("consumption_cache_name")))
if st.session_state.get("patient_df_cache") is not None:
    _att_lines.append(("Patient IP/OP", st.session_state.get("patient_cache_name")))
if st.session_state.get("cancelled_df_cache") is not None:
    _att_lines.append(("Cancelled POs", st.session_state.get("cancelled_cache_name")))
if st.session_state.get("item_cat_df_cache") is not None:
    _att_lines.append(("Item → Category sheet", st.session_state.get("item_cat_cache_name")))
with st.expander("Setup summary — loaded files & mapping checklist", expanded=True):
    st.markdown(
        f"**Purchase data:** `{st.session_state.purchase_file_label}` — "
        f"**{len(df_raw):,}** rows, **{len(df_raw.columns)}** columns."
    )
    if _att_lines:
        st.markdown("**Optional uploads (in session):**")
        for title, nm in _att_lines:
            st.markdown(f"- {title}: `{nm}`")
    else:
        st.caption("No optional files in session yet (consumption, patient, cancelled PO, item category).")
    st.markdown("---")
    st.markdown("**Required column mapping**")
    _req_rows = [
        ("Date", date_col),
        ("Item", item_col),
        ("Vendor", vendor_col),
        ("Quantity", qty_col),
        ("GRN Value", grn_value_col),
        ("PO Number", po_col),
    ]
    for label, val in _req_rows:
        if val:
            st.markdown(f"- **{label}:** `{val}`")
        else:
            st.markdown(f"- **{label}:** *Not selected (required)*")
    _opt_rows = [
        ("Unit / Branch", unit_col if unit_col != "(optional)" else None),
        ("Category", category_col if category_col != "(optional)" else None),
        ("Subcategory", subcategory_col if subcategory_col != "(optional)" else None),
        ("PO Amount", po_amount_col if po_amount_col != "(optional)" else None),
    ]
    st.markdown("**Optional (recommended for full reports)**")
    for label, val in _opt_rows:
        if val:
            st.markdown(f"- **{label}:** `{val}`")
        else:
            st.markdown(f"- **{label}:** —")
    patient_ready = patient_col_map is not None
    st.markdown("---")
    st.markdown(
        f"**Patient analytics:** {'Mapped' if patient_ready else '— Upload patient file + map Month/Unit/IP or OP'}"
    )
    if consumption_col_map:
        st.markdown("**Consumption:** Mapped (central allocation / AMC sheets where applicable)")

required = [date_col, item_col, vendor_col, qty_col, grn_value_col, po_col]
if any(not c for c in required):
    st.warning("Please select all required columns (Date, Item, Vendor, Quantity, GRN Value, PO Number).")
    st.stop()

# ---------- PREVIEW ----------
with st.expander("Preview uploaded data (first 10 rows)", expanded=False):
    st.dataframe(df_raw.head(10), use_container_width=True)

# ---------- PROCESS & ANALYTICS ----------
def _apply_cat_branch_compare_highlights(writer, worksheet, df_cmp: pd.DataFrame) -> None:
    """Highlight max branch column per row on Cat vs Branch Compare sheet."""
    if df_cmp is None or df_cmp.empty or "Highest_Unit" not in df_cmp.columns:
        return
    cols = list(df_cmp.columns)
    try:
        hi = cols.index("Highest_Unit")
    except ValueError:
        return
    if hi <= 2:
        return
    unit_cols = cols[2:hi]
    if not unit_cols:
        return
    fmt = writer.book.add_format({"bg_color": "#FFF2CC", "bold": True})
    for i in range(len(df_cmp)):
        vals = []
        for c in unit_cols:
            v = df_cmp.iloc[i][c]
            try:
                vals.append(float(v) if pd.notna(v) else 0.0)
            except (TypeError, ValueError):
                vals.append(0.0)
        if not vals or max(vals) <= 0:
            continue
        max_j = max(range(len(vals)), key=lambda j: vals[j])
        excel_row = i + 1
        excel_col = 3 + max_j
        v_out = df_cmp.iloc[i][unit_cols[max_j]]
        worksheet.write(excel_row, excel_col, v_out, fmt)


def _build_purchase_head_kpi_section(po_dedup: pd.DataFrame, df: pd.DataFrame, col_map: dict) -> pd.DataFrame:
    """Executive KPI table for Master Summary and purchase-head review (PO-level)."""
    LAKH = 1e5
    rows = []
    tot_pv = float(po_dedup["Amount"].sum())
    tot_gv = float(po_dedup["GRN_Value"].sum())
    gap = tot_pv - tot_gv
    gap_pct = (gap / tot_pv * 100.0) if tot_pv > 0 else 0.0
    n_po = int(po_dedup["PO_Number"].nunique())
    n_vend = int(po_dedup["Vendor"].nunique())
    n_items = int(po_dedup["Item"].nunique())

    if df is not None and not df.empty and "Date" in df.columns:
        dt = pd.to_datetime(df["Date"], errors="coerce").dropna()
        if len(dt):
            period = f"{dt.min().strftime('%d-%b-%Y')} → {dt.max().strftime('%d-%b-%Y')}"
        else:
            period = "—"
    else:
        period = "—"
    rows.append({"Metric": "Reporting period", "Value": period, "Detail (lakhs / %)": ""})
    rows.append({"Metric": "Total PO value (committed)", "Value": f"₹ {tot_pv:,.0f}", "Detail (lakhs / %)": f"{tot_pv / LAKH:,.0f} lakhs"})
    rows.append({"Metric": "Total GRN value (received)", "Value": f"₹ {tot_gv:,.0f}", "Detail (lakhs / %)": f"{tot_gv / LAKH:,.0f} lakhs"})
    rows.append({"Metric": "PO vs GRN gap (unreceived / timing)", "Value": f"₹ {gap:,.0f}", "Detail (lakhs / %)": f"{gap_pct:.0f}% of PO value"})
    rows.append({"Metric": "Unique purchase orders (POs)", "Value": f"{n_po:,}", "Detail (lakhs / %)": ""})
    rows.append({"Metric": "Unique vendors", "Value": f"{n_vend:,}", "Detail (lakhs / %)": ""})
    rows.append({"Metric": "Unique items (SKU / line)", "Value": f"{n_items:,}", "Detail (lakhs / %)": ""})

    has_unit = col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"].astype(str).str.strip() != "").any()
    if has_unit:
        uu = po_dedup[po_dedup["Unit"].astype(str).str.strip() != ""].groupby("Unit")["Amount"].sum().sort_values(ascending=False)
        n_u = len(uu)
        rows.append({"Metric": "Branches / units in data", "Value": str(n_u), "Detail (lakhs / %)": ""})
        if len(uu) > 0:
            top_u, top_a = uu.index[0], float(uu.iloc[0])
            rows.append({"Metric": "Top unit by PO value", "Value": str(top_u), "Detail (lakhs / %)": f"{top_a / LAKH:,.0f} lakhs"})

    if col_map.get("category") and "Category" in po_dedup.columns:
        cg = po_dedup[po_dedup["Category"].astype(str).str.strip() != ""]
        if not cg.empty:
            grand = float(cg["Amount"].sum())
            cat_tot = cg.groupby("Category")["Amount"].sum().sort_values(ascending=False)
            if len(cat_tot) > 0:
                c1, a1 = cat_tot.index[0], float(cat_tot.iloc[0])
                pct1 = (a1 / grand * 100) if grand > 0 else 0
                rows.append({"Metric": "Largest spend category", "Value": str(c1), "Detail (lakhs / %)": f"{a1 / LAKH:,.0f} lakhs ({pct1:.0f}%)"})
        cu = po_dedup["Category"].astype(str).str.upper()
        maint = float(po_dedup[cu.str.contains("MAINT|AMC", na=False)]["Amount"].sum())
        sub = float(po_dedup[cu.str.contains("SUBSCRIPTION|RENEWAL", na=False)]["Amount"].sum())
        if maint > 0:
            rows.append({"Metric": "Maintenance & AMC (category match)", "Value": f"₹ {maint:,.0f}", "Detail (lakhs / %)": f"{maint / LAKH:,.0f} lakhs"})
        if sub > 0:
            rows.append({"Metric": "Subscription & renewals (category match)", "Value": f"₹ {sub:,.0f}", "Detail (lakhs / %)": f"{sub / LAKH:,.0f} lakhs"})

    if "Is_Central" in po_dedup.columns:
        cen = po_dedup[po_dedup["Is_Central"] == True]  # noqa: E712
        if not cen.empty:
            ca = float(cen["Amount"].sum())
            rows.append({"Metric": "Central / hub procurement (tagged)", "Value": f"₹ {ca:,.0f}", "Detail (lakhs / %)": f"{ca / LAKH:,.0f} lakhs"})

    if "ContractType" in po_dedup.columns:
        ct = po_dedup["ContractType"].astype(str).str.strip().str.lower()
        rate_amt = float(po_dedup[ct.isin(["rate", "rc"])]["Amount"].sum())
        if rate_amt > 0 and tot_pv > 0:
            rows.append({"Metric": "Rate-contract spend (est.)", "Value": f"₹ {rate_amt:,.0f}", "Detail (lakhs / %)": f"{rate_amt / tot_pv * 100:.0f}% of PO value"})

    if "Order_Type" in po_dedup.columns:
        ot = po_dedup["Order_Type"].astype(str).str.upper()
        n_po_ot = int(po_dedup[ot == "PO"]["PO_Number"].nunique()) if (ot == "PO").any() else 0
        n_wo = int(po_dedup[ot == "WO"]["PO_Number"].nunique()) if (ot == "WO").any() else 0
        if n_po_ot + n_wo > 0:
            rows.append({"Metric": "PO vs WO orders (distinct PO #)", "Value": f"PO: {n_po_ot} | WO: {n_wo}", "Detail (lakhs / %)": ""})

    return pd.DataFrame(rows)


def _apply_master_summary_excel_format(writer, worksheet, df: pd.DataFrame) -> None:
    """Overwrite Master Summary sheet with header, section bands (===), and KPI tinting."""
    wb = writer.book
    fmt_header = wb.add_format({"bold": True, "bg_color": "#1F4E79", "font_color": "white", "border": 1, "valign": "vcenter"})
    fmt_section = wb.add_format({"bold": True, "bg_color": "#2F5597", "font_color": "white", "font_size": 11, "border": 1, "text_wrap": True})
    fmt_kpi = wb.add_format({"bg_color": "#E8F4FC", "border": 1, "valign": "vcenter"})
    fmt_body = wb.add_format({"border": 1, "text_wrap": True, "valign": "vcenter"})
    kpi_metrics = frozenset({
        "Reporting period", "Total PO value (committed)", "Total GRN value (received)", "PO vs GRN gap (unreceived / timing)",
        "Unique purchase orders (POs)", "Unique vendors", "Unique items (SKU / line)", "Branches / units in data",
        "Top unit by PO value", "Largest spend category", "Maintenance & AMC (category match)",
        "Subscription & renewals (category match)", "Central / hub procurement (tagged)", "Rate-contract spend (est.)",
        "PO vs WO orders (distinct PO #)",
    })
    df_out = df.reset_index(drop=True)
    ncols = len(df_out.columns)
    worksheet.freeze_panes(1, 0)
    for c in range(ncols):
        worksheet.write(0, c, df_out.columns[c], fmt_header)
    for r in range(len(df_out)):
        row_vals = [df_out.iloc[r, j] for j in range(ncols)]
        is_section = any(pd.notna(v) and "===" in str(v) for v in row_vals)
        m0 = ""
        for v in row_vals:
            if pd.notna(v) and str(v) in kpi_metrics:
                m0 = str(v)
                break
        if not m0 and ncols and pd.notna(row_vals[0]) and str(row_vals[0]) in kpi_metrics:
            m0 = str(row_vals[0])
        row_fmt = fmt_section if is_section else (fmt_kpi if m0 in kpi_metrics else fmt_body)
        for c in range(ncols):
            v = row_vals[c]
            worksheet.write(r + 1, c, v if pd.notna(v) else "", row_fmt)
    for c in range(ncols):
        worksheet.set_column(c, c, min(44, max(14, len(str(df_out.columns[c])) + 2)))


def _stack_summary_sections(sections: list) -> pd.DataFrame:
    """Stack (title, DataFrame) pairs with section headers and blank rows. Columns are unioned."""
    blocks = []
    ordered_cols = []
    for title, sdf in sections:
        if sdf is None:
            continue
        if isinstance(sdf, pd.DataFrame) and sdf.empty:
            continue
        for c in sdf.columns:
            if c not in ordered_cols:
                ordered_cols.append(c)
    if not ordered_cols:
        return pd.DataFrame({"Note": ["No data for master summary."]})
    for title, sdf in sections:
        if sdf is None or (isinstance(sdf, pd.DataFrame) and sdf.empty):
            continue
        hdr = pd.DataFrame(columns=ordered_cols)
        hdr.loc[0, ordered_cols[0]] = f"=== {title} ==="
        blocks.append(hdr)
        blocks.append(sdf.reindex(columns=ordered_cols))
        blocks.append(pd.DataFrame([{c: np.nan for c in ordered_cols}]))
    return pd.concat(blocks, ignore_index=True)


def build_master_summary_sheet(
    po_dedup: pd.DataFrame,
    df: pd.DataFrame,
    col_map: dict,
    grn_upload_deduped: pd.DataFrame = None,
) -> pd.DataFrame:
    """
    One-sheet executive summary: unit totals (PO/GRN), top 10 vendors & items (unit-wise),
    top 10 items apple-to-apple (PO count, qty, amount per unit), category value (+ unit split).
    Monetary columns use full rupee amounts with 2 decimal places (no crore scaling).
    If grn_upload_deduped is set, adds PO vs GRN-upload totals and Unit × FY matrix from that file.
    """
    sections = []

    has_unit = col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"].astype(str).str.strip() != "").any()
    has_cat = col_map.get("category") and "Category" in po_dedup.columns and (po_dedup["Category"].astype(str).str.strip() != "").any()

    # --- 1) Unit-wise: PO count, PO value, GRN count, GRN value ---
    if has_unit:
        u_po = po_dedup.groupby("Unit", as_index=False).agg(
            PO_count=("PO_Number", "nunique"),
            PO_value=("Amount", "sum"),
            GRN_value=("GRN_Value", "sum"),
        )
        d_raw = df.copy()
        d_raw["Unit"] = d_raw["Unit"].astype(str).str.strip()
        d_raw = d_raw[d_raw["Unit"] != ""]
        if not d_raw.empty:
            if "GRN_Number" in d_raw.columns:
                def _grn_nunique(s):
                    t = s.astype(str).str.strip()
                    t = t[(t != "") & (t.str.lower() != "nan")]
                    return t.nunique()

                grn_n = d_raw.groupby("Unit")["GRN_Number"].apply(_grn_nunique)
            else:
                grn_n = d_raw.groupby("Unit").size()
            grn_df = grn_n.reset_index(name="GRN_count")
            u_po = u_po.merge(grn_df, on="Unit", how="left")
            u_po["GRN_count"] = u_po["GRN_count"].fillna(0).astype(np.int64)
        else:
            u_po["GRN_count"] = 0
        u_po["PO_value (₹)"] = pd.to_numeric(u_po["PO_value"], errors="coerce").fillna(0).round(2)
        u_po["GRN_value (₹)"] = pd.to_numeric(u_po["GRN_value"], errors="coerce").fillna(0).round(2)
        u_po = u_po.sort_values("PO_value", ascending=False)
        unit_tbl = u_po[
            ["Unit", "PO_count", "PO_value (₹)", "GRN_count", "GRN_value (₹)"]
        ].copy()
        unit_tbl.insert(0, "#", range(1, len(unit_tbl) + 1))
        sections.append(("UNIT TOTALS — PO count, PO value (₹), GRN line count, GRN value (₹)", unit_tbl))
    else:
        tot_po = po_dedup["PO_Number"].nunique()
        tot_pv = po_dedup["Amount"].sum()
        tot_gv = po_dedup["GRN_Value"].sum()
        grn_lines = len(df) if df is not None and not df.empty else 0
        sections.append((
            "OVERALL TOTALS (map Unit for branch-wise breakdown)",
            pd.DataFrame({
                "PO_count": [tot_po],
                "PO_value (₹)": [round(float(tot_pv), 2)],
                "GRN_line_count": [grn_lines],
                "GRN_value (₹)": [round(float(tot_gv), 2)],
            }),
        ))

    # --- 2) Top 10 vendors by value + unit-wise amount (₹, 2 dp) ---
    top_v = po_dedup.groupby("Vendor")["Amount"].sum().nlargest(10).index.tolist()
    if top_v:
        vs = po_dedup[po_dedup["Vendor"].isin(top_v)].copy()
        if has_unit:
            pv = vs.groupby(["Vendor", "Unit"])["Amount"].sum().unstack(fill_value=0)
            pv["Total (₹)"] = pv.sum(axis=1)
            for c in pv.columns:
                if c != "Total (₹)":
                    pv[c] = pd.to_numeric(pv[c], errors="coerce").fillna(0).round(2)
            pv["Total (₹)"] = pd.to_numeric(pv["Total (₹)"], errors="coerce").fillna(0).round(2)
            pv = pv.sort_values("Total (₹)", ascending=False).reset_index()
        else:
            pv = vs.groupby("Vendor", as_index=False).agg(Total_rupees=("Amount", lambda x: round(float(x.sum()), 2)))
            pv = pv.rename(columns={"Total_rupees": "Total (₹)"}).sort_values("Total (₹)", ascending=False)
        pv.insert(0, "Rank", range(1, len(pv) + 1))
        sections.append(("TOP 10 VENDORS — value (₹) by unit", pv))

    # --- 3) Top 10 items by value + unit-wise amount (₹, 2 dp) ---
    top_i = po_dedup.groupby("Item")["Amount"].sum().nlargest(10).index.tolist()
    if top_i:
        im = po_dedup[po_dedup["Item"].isin(top_i)].copy()
        if has_unit:
            pi = im.groupby(["Item", "Unit"])["Amount"].sum().unstack(fill_value=0)
            pi["Total (₹)"] = pi.sum(axis=1)
            for c in pi.columns:
                if c != "Total (₹)":
                    pi[c] = pd.to_numeric(pi[c], errors="coerce").fillna(0).round(2)
            pi["Total (₹)"] = pd.to_numeric(pi["Total (₹)"], errors="coerce").fillna(0).round(2)
            pi = pi.sort_values("Total (₹)", ascending=False).reset_index()
        else:
            pi = im.groupby("Item", as_index=False).agg(Total_rupees=("Amount", lambda x: round(float(x.sum()), 2)))
            pi = pi.rename(columns={"Total_rupees": "Total (₹)"}).sort_values("Total (₹)", ascending=False)
        pi.insert(0, "Rank", range(1, len(pi) + 1))
        sections.append(("TOP 10 ITEMS — value (₹) by unit", pi))

    # --- 4) Top 10 items apple-to-apple: PO count, Qty, Amount per unit ---
    if has_unit:
        sub_iu = po_dedup[
            (po_dedup["Item"].astype(str).str.strip() != "") & (po_dedup["Unit"].astype(str).str.strip() != "")
        ].copy()
        sub_iu["Item"] = sub_iu["Item"].astype(str).str.strip()
        sub_iu["Unit"] = sub_iu["Unit"].astype(str).str.strip()
        if not sub_iu.empty:
            top10_items = sub_iu.groupby("Item")["Amount"].sum().nlargest(10).index.tolist()
            sub_top = sub_iu[sub_iu["Item"].isin(top10_items)]
            agg_iu = sub_top.groupby(["Item", "Unit"], as_index=False).agg(
                PO_count=("PO_Number", "nunique"),
                Quantity=("Quantity", "sum"),
                Amount=("Amount", "sum"),
            )
            units_sorted = sorted(agg_iu["Unit"].unique())
            pt_po = agg_iu.pivot_table(index="Item", columns="Unit", values="PO_count", aggfunc="sum", fill_value=0)
            pt_qty = agg_iu.pivot_table(index="Item", columns="Unit", values="Quantity", aggfunc="sum", fill_value=0)
            pt_amt = agg_iu.pivot_table(index="Item", columns="Unit", values="Amount", aggfunc="sum", fill_value=0)
            idx = pt_amt.index.astype(str)
            # Index must match pivot rows or branch columns mis-align (all NaN in Excel)
            apple = pd.DataFrame({"Item": idx}, index=pt_amt.index)
            if has_cat:
                cat_first = sub_top.groupby("Item", sort=False)["Category"].first()
                apple["Category"] = apple["Item"].map(cat_first).fillna("").astype(str).str.strip()
            else:
                apple["Category"] = ""
            for u in units_sorted:
                po_col = pt_po[u] if u in pt_po.columns else pd.Series(0.0, index=pt_amt.index)
                qty_col = pt_qty[u] if u in pt_qty.columns else pd.Series(0.0, index=pt_amt.index)
                amt_col = pt_amt[u] if u in pt_amt.columns else pd.Series(0.0, index=pt_amt.index)
                apple[f"{u} PO count"] = po_col.reindex(pt_amt.index).fillna(0).round(0).astype(np.int64)
                apple[f"{u} Qty"] = qty_col.reindex(pt_amt.index).fillna(0).round(2)
                apple[f"{u} Amount (₹)"] = pd.to_numeric(amt_col.reindex(pt_amt.index), errors="coerce").fillna(0).round(2)
            apple["_t"] = apple[[c for c in apple.columns if c.endswith("Amount (₹)")]].sum(axis=1)
            apple = apple.sort_values("_t", ascending=False).drop(columns=["_t"]).reset_index(drop=True)
            apple.insert(0, "S.No", range(1, len(apple) + 1))
            sections.append(("TOP 10 ITEMS — apple-to-apple by unit (PO count, Qty, Amount ₹)", apple))

    # --- 5) Category: value, % of total, unit split (₹, 2 dp) ---
    if has_cat:
        cg = po_dedup[po_dedup["Category"].astype(str).str.strip() != ""].copy()
        if not cg.empty:
            cat_tot = cg.groupby("Category")["Amount"].sum().reset_index()
            grand = cat_tot["Amount"].sum()
            cat_tot["% of total"] = np.where(grand > 0, (cat_tot["Amount"] / grand * 100).round(2), 0.0)
            cat_tot["Amount (₹)"] = pd.to_numeric(cat_tot["Amount"], errors="coerce").fillna(0).round(2)
            if has_unit:
                cu = cg.groupby(["Category", "Unit"])["Amount"].sum().unstack(fill_value=0)
                cu = cu.apply(pd.to_numeric, errors="coerce").fillna(0).round(2)
                cu.columns = [f"{c} (₹)" for c in cu.columns]
                cat_tbl = cat_tot.merge(cu, left_on="Category", right_index=True, how="left")
                cat_tbl = cat_tbl.drop(columns=["Amount"], errors="ignore")
            else:
                cat_tbl = cat_tot.drop(columns=["Amount"], errors="ignore")
            cat_tbl = cat_tbl.sort_values("Amount (₹)", ascending=False)
            cat_tbl.insert(0, "S.No", range(1, len(cat_tbl) + 1))
            sections.append(("CATEGORY — value (₹), % of total, unit-wise (₹)", cat_tbl))

    kpi_df = _build_purchase_head_kpi_section(po_dedup, df, col_map)
    if kpi_df is not None and not kpi_df.empty:
        sections.insert(0, ("PURCHASE HEAD REVIEW — KPIs (PO-level, each PO counted once)", kpi_df))

    _ins = 1
    if "GRN_Value_GRN_Upload" in po_dedup.columns:
        base = po_dedup["PO_Amount"] if "PO_Amount" in po_dedup.columns else po_dedup["Amount"]
        t_po = float(pd.to_numeric(base, errors="coerce").fillna(0).sum())
        t_gu = float(pd.to_numeric(po_dedup["GRN_Value_GRN_Upload"], errors="coerce").fillna(0).sum())
        exec_tbl = pd.DataFrame({
            "Metric": [
                "PO amount total (main purchase file, PO-level)",
                "GRN value total (separate GRN upload file, de-duplicated by PO #)",
                "Difference (PO amount − GRN upload) (₹)",
            ],
            "Value (₹)": [round(t_po, 2), round(t_gu, 2), round(t_po - t_gu, 2)],
        })
        sections.insert(_ins, ("PO vs GRN UPLOAD FILE — totals (merged by PO #)", exec_tbl))
        _ins += 1

    if grn_upload_deduped is not None and not grn_upload_deduped.empty:
        sub_uf = grn_upload_deduped[
            (grn_upload_deduped["Unit"].astype(str).str.strip() != "")
            & (grn_upload_deduped["FY"].astype(str).str.strip() != "")
        ]
        if not sub_uf.empty:
            pivot_uf = sub_uf.pivot_table(index="Unit", columns="FY", values="GRN_Value", aggfunc="sum", fill_value=0).round(2)
            fy_order = sorted(pivot_uf.columns.astype(str))
            pivot_uf = pivot_uf.reindex(columns=fy_order)
            pivot_uf["Row Total (₹)"] = pivot_uf.sum(axis=1).round(2)
            pivot_uf = pivot_uf.reset_index().sort_values("Row Total (₹)", ascending=False)
            tot = {c: round(float(sub_uf[sub_uf["FY"].astype(str) == str(c)]["GRN_Value"].sum()), 2) for c in fy_order}
            tot["Unit"] = "— GRAND TOTAL —"
            tot["Row Total (₹)"] = round(float(sub_uf["GRN_Value"].sum()), 2)
            pivot_uf = pd.concat([pivot_uf, pd.DataFrame([tot])], ignore_index=True)
            pivot_uf.insert(0, "S.No", range(1, len(pivot_uf) + 1))
            sections.insert(_ins, ("GRN UPLOAD FILE — Unit × India FY (₹, de-duplicated)", pivot_uf))
        else:
            sections.insert(_ins, (
                "GRN UPLOAD FILE — Unit × India FY",
                pd.DataFrame({"Note": ["Map Unit and Date on the GRN upload for this matrix."]}),
            ))

    if not sections:
        return pd.DataFrame({"Note": ["Insufficient data for master summary."]})
    return _stack_summary_sections(sections)


def _patient_category_ip_op_meta(category: str, patient_col_map: dict) -> dict:
    """Classify purchase Category vs IP (admissions) and OP (consultations) using mapped keyword lists."""
    gen_pct = float(patient_col_map.get("general_direct_pct", 50)) / 100.0
    legacy = [x.strip() for x in (patient_col_map.get("direct_categories") or []) if x.strip()]
    ip_dir = [x.strip() for x in (patient_col_map.get("ip_direct_categories") or legacy) if x.strip()]
    ip_ind = [x.strip() for x in (patient_col_map.get("ip_indirect_categories") or []) if x.strip()]
    op_dir = [x.strip() for x in (patient_col_map.get("op_direct_categories") or legacy) if x.strip()]
    op_ind = [x.strip() for x in (patient_col_map.get("op_indirect_categories") or []) if x.strip()]

    def _one(c: str, direct_kw: list, indirect_kw: list) -> tuple:
        c = str(c).strip()
        for d in direct_kw:
            if d and d.lower() in c.lower():
                if "general" in d.lower():
                    return "Direct (partial)", gen_pct
                return "Direct", 1.0
        for ind in indirect_kw:
            if ind and ind.lower() in c.lower():
                return "Indirect", 0.0
        return "Indirect", 0.0

    ip_l, ip_f = _one(category, ip_dir, ip_ind)
    op_l, op_f = _one(category, op_dir, op_ind)
    ip_pct = round(float(ip_f) * 100.0, 2)
    op_pct = round(float(op_f) * 100.0, 2)
    return {
        "ip_label": ip_l, "ip_frac": ip_f,
        "op_label": op_l, "op_frac": op_f,
        "ip_direct_impact_pct": ip_pct,
        "op_direct_impact_pct": op_pct,
    }


def build_executive_management_review(
    po_dedup: pd.DataFrame,
    col_map: dict,
    patient_df: pd.DataFrame = None,
    patient_col_map: dict = None,
) -> dict:
    """
    Management-style alerts (governance, central vs decentral, vendor concentration, unit vs patient share),
    monthly total vs central trend, Pareto detail, and per-patient direct/indirect splits (uses category mapper).
    """
    out: dict = {}
    if po_dedup is None or po_dedup.empty:
        out["Executive_Management_Alerts"] = pd.DataFrame({"Note": ["No PO-level data for executive review."]})
        return out

    w = po_dedup.copy()
    total_amt = float(w["Amount"].sum())
    total_po = int(w["PO_Number"].nunique())
    alerts: list = []

    # --- Governance: regularised POs ---
    if "Is_Regularised" in w.columns:
        reg_n = int(w.loc[w["Is_Regularised"] == True, "PO_Number"].nunique())  # noqa: E712
        pct_reg = (reg_n / total_po * 100.0) if total_po else 0.0
        pri = "High" if pct_reg >= 10 else ("Medium" if pct_reg >= 5 else "Low")
        alerts.append({
            "Priority": pri,
            "Alert_Type": "Governance",
            "Title": f"{pct_reg:.1f}% Regularised POs — Governance / post-facto buying",
            "Detail": (
                f"{reg_n:,} of {total_po:,} distinct POs have invoice date before PO date. "
                "Indicates emergency buying, approval bypass, or process gaps. Set unit-level reduction targets."
            ),
        })

    # --- Central vs decentralised ---
    if "Is_Central" in w.columns and total_amt > 0:
        cen_amt = float(w.loc[w["Is_Central"] == True, "Amount"].sum())  # noqa: E712
        pct_cen = (cen_amt / total_amt * 100.0)
        pct_dec = 100.0 - pct_cen
        if pct_dec >= 40.0:
            alerts.append({
                "Priority": "Medium",
                "Alert_Type": "Centralisation",
                "Title": f"{pct_dec:.1f}% Spend is Decentralized — Scale Benefits at Risk",
                "Detail": (
                    f"Only ₹{cen_amt:,.0f} of ₹{total_amt:,.0f} is centrally tagged (keywords / central buying unit). "
                    "Enterprise volume discounts may be underused; review central procurement and hub buying."
                ),
            })

    # --- Vendor Pareto ---
    vn = w["Vendor"].astype(str).str.strip().replace("", "(blank)")
    vend = w.assign(_v=vn).groupby("_v")["Amount"].sum().sort_values(ascending=False)
    n_v = int(len(vend))
    if n_v > 0 and total_amt > 0:
        cum = vend.cumsum()
        n80 = int(np.searchsorted(cum.values, 0.80 * total_amt, side="left") + 1)
        n80 = min(max(n80, 1), n_v)
        tail_v = n_v - n80
        alerts.append({
            "Priority": "Medium",
            "Alert_Type": "Vendors",
            "Title": f"{n_v} Vendors for ₹{total_amt:,.0f} — Vendor base shape",
            "Detail": (
                f"About {n80} vendors account for the first ~80% of spend; {tail_v} vendors share the long tail. "
                "Rationalise low-value tail vendors where feasible."
            ),
        })

    # --- Unit vs patient volume (overspending vs share) ---
    has_unit = "Unit" in w.columns and (w["Unit"].astype(str).str.strip() != "").any()
    if has_unit and patient_df is not None and patient_col_map and patient_col_map.get("unit"):
        try:
            pt = patient_df.copy()
            m_series = pt[patient_col_map["month"]]
            pt["YearMonth"] = pd.to_datetime(m_series, errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
            pt["Unit"] = pt[patient_col_map["unit"]].astype(str).str.strip()
            if patient_col_map.get("unit_mapping"):
                mp2 = {}
                for part in str(patient_col_map["unit_mapping"]).split(","):
                    part = part.strip()
                    if "=" in part:
                        loc, code = part.split("=", 1)
                        mp2[loc.strip()] = code.strip()
                        mp2[loc.strip().upper()] = code.strip()
                pt["Unit"] = pt["Unit"].replace(mp2)
            ipc = patient_col_map.get("ip")
            opc = patient_col_map.get("op")
            pt["IP"] = pd.to_numeric(pt[ipc], errors="coerce").fillna(0) if ipc else 0
            pt["OP"] = pd.to_numeric(pt[opc], errors="coerce").fillna(0) if opc else 0
            pt["Total_Patients"] = pt["IP"] + pt["OP"]
            pt_agg = pt.groupby("Unit").agg(
                IP_Admissions=("IP", "sum"),
                OP_Consultations=("OP", "sum"),
                Total_Patients=("Total_Patients", "sum"),
            ).reset_index()
            pt_agg = pt_agg[pt_agg["Unit"].astype(str).str.strip() != ""]
            su = w[w["Unit"].astype(str).str.strip() != ""].groupby("Unit")["Amount"].sum()
            tot_pat = float(pt_agg["Total_Patients"].sum()) or 1.0
            tot_spend_u = float(su.sum()) or 1.0
            bench_rows = []
            for u in su.index:
                a = float(su.loc[u])
                pct_spend = (a / tot_spend_u * 100.0) if tot_spend_u else 0.0
                pr = pt_agg[pt_agg["Unit"] == u]
                tp = float(pr["Total_Patients"].iloc[0]) if not pr.empty else 0.0
                pct_pat = (tp / tot_pat * 100.0) if tot_pat else 0.0
                gap = pct_spend - pct_pat
                flag = ""
                if tp > 0 and gap > 5.0:
                    flag = "Spend share exceeds patient share — validate vs beds / case mix"
                elif tp > 0 and gap < -5.0:
                    flag = "Spend share below patient share — review central allocation"
                bench_rows.append({
                    "Unit": u,
                    "Spend (₹)": round(a, 2),
                    "% of group spend": round(pct_spend, 2),
                    "Total patients": int(tp),
                    "% of group patients": round(pct_pat, 2),
                    "Spend % minus patient %": round(gap, 2),
                    "Review flag": flag,
                })
            bench_df = pd.DataFrame(bench_rows).sort_values("Spend (₹)", ascending=False)
            bench_df.insert(0, "S.No", range(1, len(bench_df) + 1))
            out["Unit_Spend_vs_Patient_Benchmark"] = bench_df
            top_u = bench_df.iloc[0]
            if str(top_u.get("Review flag", "")):
                alerts.append({
                    "Priority": "Medium",
                    "Alert_Type": "Unit mix",
                    "Title": f"{top_u['Unit']} — Disproportionate spend vs patient share",
                    "Detail": (
                        f"{top_u['Unit']} has {top_u['% of group spend']:.1f}% of spend vs {top_u['% of group patients']:.1f}% of patients. "
                        "Validate against bed occupancy, case mix, and central purchases before conclusions."
                    ),
                })
        except Exception as e:
            out["Unit_Spend_vs_Patient_Benchmark"] = pd.DataFrame({
                "Note": [f"Could not build unit vs patient benchmark: {str(e)[:120]}"],
            })
    else:
        out["Unit_Spend_vs_Patient_Benchmark"] = pd.DataFrame({
            "Note": ["Map Unit on purchase data and upload patient file with Unit + IP/OP for spend vs patient benchmark."],
        })

    # --- Repeated / high-frequency procurement ---
    if "Item" in w.columns:
        ipo = w.groupby(w["Item"].astype(str).str.strip())["PO_Number"].nunique().sort_values(ascending=False)
        if len(ipo) > 0 and ipo.iloc[0] >= 3:
            top_i, top_n = ipo.index[0], int(ipo.iloc[0])
            alerts.append({
                "Priority": "Low",
                "Alert_Type": "Repetition",
                "Title": f"Frequent purchase pattern — {str(top_i)[:60]}",
                "Detail": f"{top_n} distinct POs for this item — consider rate contracts, bulk terms, or standardisation.",
            })

    out["Executive_Management_Alerts"] = pd.DataFrame(alerts) if alerts else pd.DataFrame({
        "Note": ["No alerts generated (thresholds not met or add Invoice Date / Central tags / patient data)."],
    })

    # --- Monthly trend: total vs central ---
    if "YearMonth" in w.columns and w["YearMonth"].notna().any():
        months = sorted(w["YearMonth"].dropna().unique(), key=lambda x: str(x))
        trend_rows = []
        for ym in months:
            sub = w[w["YearMonth"] == ym]
            tot = float(sub["Amount"].sum())
            if "Is_Central" in sub.columns:
                cen = float(sub.loc[sub["Is_Central"] == True, "Amount"].sum())  # noqa: E712
            else:
                cen = 0.0
            trend_rows.append({
                "YearMonth": str(ym),
                "Total_Spend (₹)": round(tot, 2),
                "Central_Spend (₹)": round(cen, 2),
                "Non_Central_Spend (₹)": round(tot - cen, 2),
                "Total_Spend (₹ Cr)": round(tot / 1e7, 4),
                "Central_Spend (₹ Cr)": round(cen / 1e7, 4),
            })
        out["Monthly_Procurement_Trend"] = pd.DataFrame(trend_rows)
    else:
        out["Monthly_Procurement_Trend"] = pd.DataFrame({"Note": ["YearMonth missing — ensure PO dates map correctly."]})

    # --- Vendor Pareto detail sheet ---
    if n_v > 0 and total_amt > 0:
        vd = vend.reset_index().rename(columns={"_v": "Vendor", "Amount": "Amount (₹)"})
        vd["% of total"] = (vd["Amount (₹)"] / total_amt * 100.0).round(4)
        vd["Cumulative %"] = (vd["Amount (₹)"].cumsum() / total_amt * 100.0).round(4)
        vd["Amount (₹)"] = vd["Amount (₹)"].round(2)
        vd.insert(0, "Rank", range(1, len(vd) + 1))
        out["Vendor_Pareto_Detail"] = vd
    else:
        out["Vendor_Pareto_Detail"] = pd.DataFrame({"Note": ["No vendor spend to analyse."]})

    # --- Per-patient direct / indirect (category mapper) ---
    has_cat = col_map.get("category") and "Category" in w.columns and (w["Category"].astype(str).str.strip() != "").any()
    if (
        has_cat
        and has_unit
        and patient_df is not None
        and patient_col_map
        and patient_col_map.get("unit")
    ):
        try:
            pt = patient_df.copy()
            m_series = pt[patient_col_map["month"]]
            pt["YearMonth"] = pd.to_datetime(m_series, errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
            pt["Unit"] = pt[patient_col_map["unit"]].astype(str).str.strip()
            if patient_col_map.get("unit_mapping"):
                mp2 = {}
                for part in str(patient_col_map["unit_mapping"]).split(","):
                    part = part.strip()
                    if "=" in part:
                        loc, code = part.split("=", 1)
                        mp2[loc.strip()] = code.strip()
                        mp2[loc.strip().upper()] = code.strip()
                pt["Unit"] = pt["Unit"].replace(mp2)
            ipc = patient_col_map.get("ip")
            opc = patient_col_map.get("op")
            pt["IP"] = pd.to_numeric(pt[ipc], errors="coerce").fillna(0) if ipc else 0
            pt["OP"] = pd.to_numeric(pt[opc], errors="coerce").fillna(0) if opc else 0
            pt["Total_Patients"] = pt["IP"] + pt["OP"]
            pt_agg = pt.groupby("Unit").agg(
                IP_Admissions=("IP", "sum"),
                OP_Consultations=("OP", "sum"),
                Total_Patients=("Total_Patients", "sum"),
            ).reset_index()
            exclude_cat = patient_col_map.get("exclude_category")
            po_use = w[(w["Category"].astype(str).str.strip() != "") & (w["Unit"].astype(str).str.strip() != "")].copy()
            if exclude_cat and "Category" in po_use.columns:
                po_use = po_use[po_use["Category"] != exclude_cat]
            if po_use.empty:
                raise ValueError("No category rows for direct/indirect split")
            _pmeta = po_use["Category"].apply(lambda c: _patient_category_ip_op_meta(c, patient_col_map))
            po_use["IP_Direct_Fraction"] = _pmeta.apply(lambda m: m["ip_frac"])
            po_use["OP_Direct_Fraction"] = _pmeta.apply(lambda m: m["op_frac"])
            po_use["IP_Direct_Amount"] = po_use["Amount"] * po_use["IP_Direct_Fraction"]
            po_use["IP_Indirect_Amount"] = po_use["Amount"] - po_use["IP_Direct_Amount"]
            po_use["OP_Direct_Amount"] = po_use["Amount"] * po_use["OP_Direct_Fraction"]
            po_use["OP_Indirect_Amount"] = po_use["Amount"] - po_use["OP_Direct_Amount"]

            agg_u = po_use.groupby("Unit").agg(
                IP_Direct=("IP_Direct_Amount", "sum"),
                IP_Indirect=("IP_Indirect_Amount", "sum"),
                OP_Direct=("OP_Direct_Amount", "sum"),
                OP_Indirect=("OP_Indirect_Amount", "sum"),
                Total_PO_Spend=("Amount", "sum"),
            ).reset_index()
            agg_u = agg_u.merge(pt_agg, on="Unit", how="left").fillna(0)
            agg_u["IP_Direct_per_patient"] = np.where(
                agg_u["Total_Patients"] > 0, (agg_u["IP_Direct"] / agg_u["Total_Patients"]).round(2), 0.0
            )
            agg_u["IP_Indirect_per_patient"] = np.where(
                agg_u["Total_Patients"] > 0, (agg_u["IP_Indirect"] / agg_u["Total_Patients"]).round(2), 0.0
            )
            agg_u["OP_Direct_per_1000_OP"] = np.where(
                agg_u["OP_Consultations"] > 0, (agg_u["OP_Direct"] / (agg_u["OP_Consultations"] / 1000.0)).round(2), 0.0
            )
            agg_u["OP_Indirect_per_1000_OP"] = np.where(
                agg_u["OP_Consultations"] > 0, (agg_u["OP_Indirect"] / (agg_u["OP_Consultations"] / 1000.0)).round(2), 0.0
            )
            agg_u["Total_spend_per_patient"] = np.where(
                agg_u["Total_Patients"] > 0, (agg_u["Total_PO_Spend"] / agg_u["Total_Patients"]).round(2), 0.0
            )
            for c in ["IP_Direct", "IP_Indirect", "OP_Direct", "OP_Indirect", "Total_PO_Spend"]:
                agg_u[c] = pd.to_numeric(agg_u[c], errors="coerce").fillna(0).round(2)
            agg_u = agg_u.rename(columns={
                "IP_Admissions": "IP_admissions",
                "OP_Consultations": "OP_consultations",
            })
            agg_u.insert(0, "S.No", range(1, len(agg_u) + 1))
            out["Per_Patient_Direct_Indirect_by_Unit"] = agg_u

            tot_ip_d = float(agg_u["IP_Direct"].sum())
            tot_ip_i = float(agg_u["IP_Indirect"].sum())
            tot_op_d = float(agg_u["OP_Direct"].sum())
            tot_op_i = float(agg_u["OP_Indirect"].sum())
            tot_pat_all = float(agg_u["Total_Patients"].sum()) or 1.0
            tot_op_vis = float(agg_u["OP_consultations"].sum()) or 1.0
            overall = pd.DataFrame([{
                "Scope": "ALL UNITS",
                "Total_patients": int(agg_u["Total_Patients"].sum()),
                "OP_consultations": int(agg_u["OP_consultations"].sum()),
                "IP_Direct (₹)": round(tot_ip_d, 2),
                "IP_Indirect (₹)": round(tot_ip_i, 2),
                "OP_Direct (₹)": round(tot_op_d, 2),
                "OP_Indirect (₹)": round(tot_op_i, 2),
                "IP_Direct_per_patient": round(tot_ip_d / tot_pat_all, 2),
                "IP_Indirect_per_patient": round(tot_ip_i / tot_pat_all, 2),
                "Total_PO_spend_per_patient": round(float(w["Amount"].sum()) / tot_pat_all, 2),
                "OP_Direct_per_1000_OP": round(tot_op_d / (tot_op_vis / 1000.0), 2),
                "OP_Indirect_per_1000_OP": round(tot_op_i / (tot_op_vis / 1000.0), 2),
            }])
            out["Per_Patient_Direct_Indirect_Overall"] = overall
        except Exception as e:
            out["Per_Patient_Direct_Indirect_by_Unit"] = pd.DataFrame({
                "Note": [f"Direct/indirect per patient: {str(e)[:150]}"],
            })
            out["Per_Patient_Direct_Indirect_Overall"] = pd.DataFrame({
                "Note": ["See Per_Patient_Direct_Indirect_by_Unit note."],
            })
    else:
        out["Per_Patient_Direct_Indirect_by_Unit"] = pd.DataFrame({
            "Note": ["Need Category + Unit on PO data, patient file, and IP/OP direct/indirect category mapping in the Patient expander."],
        })
        out["Per_Patient_Direct_Indirect_Overall"] = out["Per_Patient_Direct_Indirect_by_Unit"].copy()

    return out


def process_and_analyze(df: pd.DataFrame, col_map: dict, high_val: float, use_sum_amount: bool = False,
                       patient_df: pd.DataFrame = None, patient_col_map: dict = None,
                       cancelled_df: pd.DataFrame = None, cancelled_col_map: dict = None,
                       item_category_map: dict = None, item_category_apply_mode: str = "fill_missing",
                       consumption_raw: pd.DataFrame = None, consumption_col_map: dict = None,
                       grn_upload_df: pd.DataFrame = None, grn_upload_col_map: dict = None) -> dict:
    """
    Build analytics with PO-level deduplication for aggregates (one row per PO in internal summaries).
    **Raw_Data_PO_Deduped** is line-level (one row per GRN/item line): PO amount and GRN-upload totals appear
    only on the **first** row of each PO so summing PO value is not duplicated; other sheets still use
    **PO_Summary_One_Row_Per_PO** (one row per PO) for category/unit analytics that need PO-level rows.
    When use_sum_amount: Quantity and GRN_Value are summed across GRNs when building the PO summary row.
    When not use_sum_amount: Amount, Quantity, and GRN_Value use the first row per PO for that summary.
    Excludes POs that appear in cancelled_df from main analysis; cancelled POs shown in separate sheet.
    Optional consumption upload feeds central procurement tentative branch allocation (inventory proxy).
    Optional grn_upload_df + grn_upload_col_map: separate GRN file merged by PO # (line + summary sheets) and Master Summary.
    """
    df = df.copy()

    df["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce")
    df = df.dropna(subset=["Date"])
    if df.empty:
        return {"error": "No valid dates found. Check your Date column."}

    df["PO_Number"] = df[col_map["po"]].astype(str).str.strip()

    # Exclude cancelled POs from main analysis — reduces PO Value, GRN Value in all main sheets
    cancelled_po_numbers = set()
    if cancelled_df is not None and cancelled_col_map and not cancelled_df.empty:
        po_col = cancelled_col_map.get("po")
        if po_col and po_col in cancelled_df.columns:
            cancelled_po_numbers = set(cancelled_df[po_col].dropna().astype(str).str.strip().unique())
            cancelled_po_numbers.discard("")
            cancelled_po_numbers.discard("nan")
        if cancelled_po_numbers:
            rows_before = len(df)
            df = df[~df["PO_Number"].isin(cancelled_po_numbers)]
            # All analytics (Monthly_PO_Summary, Item_Wise, etc.) use this filtered df — PO/GRN values are reduced

    if col_map.get("grn_no"):
        df["GRN_Number"] = df[col_map["grn_no"]].astype(str).str.strip()
    else:
        df["GRN_Number"] = ""
    df["Item"] = df[col_map["item"]].astype(str).str.strip()
    if col_map.get("product_code") and col_map["product_code"] in df.columns:
        df["Product_Code"] = df[col_map["product_code"]].astype(str).str.strip()
    else:
        df["Product_Code"] = ""
    df["Vendor"] = df[col_map["vendor"]].astype(str).str.strip()
    df["Quantity"] = pd.to_numeric(df[col_map["qty"]], errors="coerce").fillna(0)
    df["GRN_Value"] = pd.to_numeric(df[col_map["grn_value"]], errors="coerce").fillna(0)
    if col_map.get("po_amount"):
        df["PO_Amount"] = pd.to_numeric(df[col_map["po_amount"]], errors="coerce").fillna(0)
    else:
        df["PO_Amount"] = df["GRN_Value"]
    if col_map.get("category"):
        df["Category"] = df[col_map["category"]].astype(str).str.strip()
        # Apply category rename/merge (e.g. Tpt Maint & Rentals → Vehicle & Transport)
        rename_map = col_map.get("category_rename")
        if rename_map:
            for part in str(rename_map).split(","):
                part = part.strip()
                if "=" in part:
                    old_name, new_name = part.split("=", 1)
                    old_name, new_name = old_name.strip(), new_name.strip()
                    if old_name:
                        df["Category"] = df["Category"].replace(old_name, new_name, regex=False)
    else:
        df["Category"] = ""
    if col_map.get("subcategory") and col_map["subcategory"] in df.columns:
        df["Subcategory"] = df[col_map["subcategory"]].astype(str).str.strip()
    else:
        df["Subcategory"] = ""
    # Central procurement: tag rows where Subcategory/Category matches keywords or Unit = central buying unit
    kw_str = col_map.get("central_purchase_keywords") or "Central Purchase,central procurement"
    kw_list = [k.strip().lower() for k in str(kw_str).split(",") if k.strip()]
    subs = df["Subcategory"].astype(str).str.lower()
    cats = df["Category"].astype(str).str.lower() if "Category" in df.columns else pd.Series([""] * len(df), index=df.index)
    mask = pd.Series(False, index=df.index)
    for k in kw_list:
        mask |= subs.str.contains(k, regex=False, na=False)
        mask |= cats.str.contains(k, regex=False, na=False)
    cu = col_map.get("central_buying_unit")
    if cu and str(cu).strip():
        mask |= df["Unit"].astype(str).str.strip().str.upper() == str(cu).strip().upper()
    df["Is_Central"] = mask
    # Apply Item Category sheet mapping (Item → Category) to MIS/purchase data
    if item_category_map and len(item_category_map) > 0:
        # Lookup uses lowercase for case-insensitive match (map built with lowercase keys)
        item_lookup = df["Item"].str.strip().str.lower().map(item_category_map).fillna("")
        if item_category_apply_mode == "replace_all":
            df["Category"] = item_lookup
        else:
            mask = (df["Category"].isna()) | (df["Category"].astype(str).str.strip() == "")
            df.loc[mask, "Category"] = item_lookup[mask]
    if col_map.get("unit"):
        df["Unit"] = df[col_map["unit"]].astype(str).str.strip()
    else:
        df["Unit"] = ""
    if col_map.get("po_wo"):
        ot = df[col_map["po_wo"]].astype(str).str.strip().str.upper()
        df["Order_Type"] = ot.replace({
            "PURCHASE ORDER": "PO", "P.O.": "PO", "P O": "PO", "PO": "PO",
            "WORK ORDER": "WO", "W.O.": "WO", "W O": "WO", "WO": "WO",
            "ANNUAL MAINTENANCE": "AMC", "ANNUAL MAINTENANCE CONTRACT": "AMC", "AMC": "AMC",
            "NAN": "", "": "",
        })
    else:
        df["Order_Type"] = ""
    df["Amount"] = df["PO_Amount"].copy() if col_map.get("po_amount") else df["GRN_Value"].copy()

    if col_map.get("rate"):
        df["Rate"] = pd.to_numeric(df[col_map["rate"]], errors="coerce")
    else:
        q = df["Quantity"].replace(0, pd.NA)
        df["Rate"] = df["GRN_Value"] / q

    df["YearMonth"] = df["Date"].dt.to_period("M").astype(str)

    if col_map.get("invoice_date"):
        df["Invoice_Date"] = pd.to_datetime(df[col_map["invoice_date"]], errors="coerce")
        df["Is_Regularised"] = (df["Invoice_Date"].notna()) & (df["Invoice_Date"] < df["Date"])
    else:
        df["Invoice_Date"] = pd.NaT
        df["Is_Regularised"] = False

    if col_map.get("contract"):
        ct = df[col_map["contract"]].astype(str).str.strip().str.lower()
        df["ContractType"] = ct.replace({
            "rate contract": "Rate", "rate": "Rate", "rc": "Rate",
            "non-rate": "Non-Rate", "non rate": "Non-Rate", "non-rate contract": "Non-Rate",
        })
    else:
        df["ContractType"] = "Unknown"

    # ---- PO DEDUPLICATION (summary): ONE ROW PER PO for KPIs / Master Summary / monthly aggregates ----
    # Same PO can have many GRN lines (multiple items). We collapse to one row per PO for those analytics.
    # Quantity & GRN_Value follow the same First vs Sum rule as Amount (see amount_per_po radio).
    grp_col = "PO_Number"
    amt_agg = "sum" if use_sum_amount else "first"
    qty_grn_agg = "sum" if use_sum_amount else "first"
    agg_dict = {
        "Date": "first",
        "Item": "first",
        "Vendor": "first",
        "Quantity": qty_grn_agg,
        "GRN_Value": qty_grn_agg,
        "Amount": amt_agg,
        "Rate": "mean",
        "YearMonth": "first",
        "ContractType": "first",
        "Product_Code": "first",
    }
    if col_map.get("category") or item_category_map:
        agg_dict["Category"] = "first"
    if col_map.get("subcategory"):
        agg_dict["Subcategory"] = "first"
    agg_dict["Is_Central"] = "max"
    if col_map.get("unit"):
        agg_dict["Unit"] = "first"
    if col_map.get("po_wo"):
        agg_dict["Order_Type"] = "first"
    if col_map.get("po_amount"):
        agg_dict["PO_Amount"] = "first"
    if "GRN_Number" in df.columns and (df["GRN_Number"] != "").any():
        agg_dict["GRN_Number"] = "first"
    if "Is_Regularised" in df.columns:
        agg_dict["Is_Regularised"] = "max"
    po_dedup = df.groupby(grp_col).agg(agg_dict).reset_index()
    grn_count = df.groupby(grp_col).size().reset_index(name="GRN_Count")
    po_dedup = po_dedup.merge(grn_count, on=grp_col, how="left")

    grn_upload_deduped = None
    if grn_upload_df is not None and grn_upload_col_map:
        po_dedup, grn_upload_deduped = merge_grn_upload_into_po_dedup(po_dedup, grn_upload_df, grn_upload_col_map)

    analytics = {}

    # Build Cancelled POs sheet from cancelled upload (Status: Cancelled = fully cancelled; Authorised = partial GRN done)
    if cancelled_df is not None and cancelled_col_map and not cancelled_df.empty:
        po_col = cancelled_col_map.get("po")
        status_col = cancelled_col_map.get("status")
        if po_col and po_col in cancelled_df.columns:
            cp = cancelled_df.copy()
            cp["PO_Number"] = cp[po_col].astype(str).str.strip()
            if status_col and status_col in cp.columns:
                cp["Status"] = cp[status_col].fillna("").astype(str).str.strip()
                # Normalise: cancelled / authorised (authorised = partial item received, GRN done for partial)
                st_upper = cp["Status"].str.upper()
                cp["Status"] = np.where(st_upper.str.contains("CANCEL"), "Cancelled",
                               np.where(st_upper.str.contains("AUTH|PARTIAL"), "Authorised (partial GRN)", cp["Status"]))
            else:
                cp["Status"] = "Cancelled"  # assume all cancelled if no status col
            out_cols = ["PO_Number", "Status"] + [c for c in cp.columns if c not in ("PO_Number", "Status", po_col, status_col)]
            out_cols = [c for c in out_cols if c in cp.columns]
            cancelled_sheet = cp[out_cols].drop_duplicates(subset=["PO_Number"], keep="first")
            cancelled_sheet = cancelled_sheet.rename(columns={"PO_Number": "PO Number"})
            cancelled_sheet.insert(0, "#", range(1, len(cancelled_sheet) + 1))
            # Add note: these POs are excluded from main analysis (PO Value & GRN Value reduced accordingly)
            analytics["Cancelled POs"] = cancelled_sheet

    raw_cols = ["PO_Number", "Date", "Item", "Vendor", "Quantity", "GRN_Value", "Amount", "Rate", "YearMonth", "ContractType", "GRN_Count"]
    if "GRN_Number" in po_dedup.columns:
        raw_cols.insert(raw_cols.index("PO_Number") + 1, "GRN_Number")
    if "Order_Type" in po_dedup.columns:
        raw_cols.insert(raw_cols.index("Item") + 1, "Order_Type")
    if "Unit" in po_dedup.columns:
        raw_cols.insert(raw_cols.index("Item") + 1, "Unit")
    raw_cols.insert(raw_cols.index("Item") + 1, "Product_Code")
    if "Category" in po_dedup.columns:
        raw_cols.insert(raw_cols.index("Item") + 1, "Category")
    if "Subcategory" in po_dedup.columns:
        if "Category" in raw_cols:
            raw_cols.insert(raw_cols.index("Category") + 1, "Subcategory")
        else:
            raw_cols.insert(raw_cols.index("Item") + 1, "Subcategory")
    if "Is_Central" in po_dedup.columns:
        raw_cols.insert(raw_cols.index("Amount"), "Is_Central")
    if col_map.get("po_amount") and "PO_Amount" in po_dedup.columns:
        raw_cols.insert(raw_cols.index("Amount") + 1, "PO_Amount")
    if "GRN_Value_GRN_Upload" in po_dedup.columns:
        if "PO_Amount" in raw_cols:
            _ix = raw_cols.index("PO_Amount") + 1
        else:
            _ix = raw_cols.index("Amount") + 1
        raw_cols.insert(_ix, "GRN_Value_GRN_Upload")
        raw_cols.insert(_ix + 1, "PO_vs_GRN_Upload_Diff")
    if "Is_Regularised" in po_dedup.columns:
        raw_cols.insert(raw_cols.index("Date") + 1, "Is_Regularised")
    if "Invoice_Date" in po_dedup.columns:
        raw_cols.insert(raw_cols.index("Date") + 1, "Invoice_Date")

    # Line-level export: keep every item/GRN row; PO amount (and merged GRN-upload totals) only on first row per PO
    po_lines_raw = df.sort_values(["PO_Number", "Date", "Item", "Product_Code"], kind="mergesort").reset_index(drop=True)
    po_lines_raw["GRN_Count"] = po_lines_raw.groupby("PO_Number")["PO_Number"].transform("count")
    first_in_po = ~po_lines_raw.duplicated(subset=["PO_Number"], keep="first")
    _merge_po_cols = ["PO_Number"]
    if "GRN_Value_GRN_Upload" in po_dedup.columns:
        _merge_po_cols.extend(["GRN_Value_GRN_Upload", "PO_vs_GRN_Upload_Diff"])
    po_lines_raw = po_lines_raw.merge(po_dedup[_merge_po_cols], on="PO_Number", how="left")
    if col_map.get("po_amount"):
        po_lines_raw.loc[~first_in_po, "PO_Amount"] = 0
        po_lines_raw.loc[~first_in_po, "Amount"] = 0
    for _mc in ("GRN_Value_GRN_Upload", "PO_vs_GRN_Upload_Diff"):
        if _mc in po_lines_raw.columns:
            po_lines_raw.loc[~first_in_po, _mc] = 0

    analytics["Raw_Data_PO_Deduped"] = po_lines_raw[[c for c in raw_cols if c in po_lines_raw.columns]].copy()
    analytics["PO_Summary_One_Row_Per_PO"] = po_dedup[[c for c in raw_cols if c in po_dedup.columns]].copy()
    all_grn_cols = ["PO_Number", "Date", "Item", "Vendor", "Quantity", "GRN_Value", "Rate", "YearMonth", "ContractType"]
    if "GRN_Number" in df.columns:
        all_grn_cols.insert(all_grn_cols.index("PO_Number") + 1, "GRN_Number")
    if col_map.get("po_amount"):
        all_grn_cols.insert(all_grn_cols.index("GRN_Value") + 1, "PO_Amount")
    if col_map.get("po_wo"):
        all_grn_cols.insert(all_grn_cols.index("Item") + 1, "Order_Type")
    if col_map.get("unit"):
        all_grn_cols.insert(all_grn_cols.index("Item") + 1, "Unit")
    if "Product_Code" in df.columns:
        all_grn_cols.insert(all_grn_cols.index("Item") + 1, "Product_Code")
    if col_map.get("category"):
        all_grn_cols.insert(all_grn_cols.index("Item") + 1, "Category")
    if "Subcategory" in df.columns:
        if "Category" in all_grn_cols:
            all_grn_cols.insert(all_grn_cols.index("Category") + 1, "Subcategory")
        else:
            all_grn_cols.insert(all_grn_cols.index("Item") + 1, "Subcategory")
    if "Is_Central" in df.columns:
        if "Subcategory" in all_grn_cols:
            all_grn_cols.insert(all_grn_cols.index("Subcategory") + 1, "Is_Central")
        elif "Category" in all_grn_cols:
            all_grn_cols.insert(all_grn_cols.index("Category") + 1, "Is_Central")
        else:
            all_grn_cols.insert(all_grn_cols.index("Item") + 1, "Is_Central")
    if "Invoice_Date" in df.columns:
        all_grn_cols.insert(all_grn_cols.index("Date") + 1, "Invoice_Date")
    if "Is_Regularised" in df.columns:
        all_grn_cols.insert(all_grn_cols.index("Date") + 1, "Is_Regularised")
    analytics["Raw_Data_All_GRNs"] = df[[c for c in all_grn_cols if c in df.columns]].copy()

    # ---- Item price variation: each purchase as columns (Pur_1_Price, Pur_1_PO, ...) + Variation ----
    pv = df[(df["Item"] != "") & (df["Quantity"] > 0)].copy()
    pv["Unit_Price_Rate"] = pd.to_numeric(pv["Rate"], errors="coerce")
    pv = pv[pv["Unit_Price_Rate"].notna() & np.isfinite(pv["Unit_Price_Rate"])]
    if not pv.empty:
        pv["Branch"] = pv["Unit"].astype(str).str.strip()
        pv.loc[pv["Branch"] == "", "Branch"] = "(Unit not mapped)"
        if "Product_Code" not in pv.columns:
            pv["Product_Code"] = ""
        pv = pv.sort_values(["Branch", "Item", "Product_Code", "Date", "PO_Number"])
        max_purchases_cap = 50
        grp_sizes = pv.groupby(["Branch", "Item", "Product_Code"], dropna=False).size()
        max_n = int(min(int(grp_sizes.max()) if len(grp_sizes) else 0, max_purchases_cap))
        wide_rows = []
        for (branch, item, pcode), g in pv.groupby(["Branch", "Item", "Product_Code"], dropna=False):
            g = g.head(max_purchases_cap)
            row = {"Branch": branch, "Item": item, "Product_Code": pcode}
            prices = []
            for i, (_, r) in enumerate(g.iterrows(), 1):
                row[f"Pur_{i}_Price"] = r["Unit_Price_Rate"]
                row[f"Pur_{i}_PO"] = str(r["PO_Number"]).strip()
                prices.append(float(r["Unit_Price_Rate"]))
            for j in range(len(g) + 1, max_n + 1):
                row[f"Pur_{j}_Price"] = np.nan
                row[f"Pur_{j}_PO"] = np.nan
            if len(prices) >= 2:
                row["Variation"] = max(prices) - min(prices)
            else:
                row["Variation"] = np.nan
            wide_rows.append(row)
        cols_order = ["Branch", "Item", "Product_Code"]
        for i in range(1, max_n + 1):
            cols_order.extend([f"Pur_{i}_Price", f"Pur_{i}_PO"])
        cols_order.append("Variation")
        wide_df = pd.DataFrame(wide_rows)
        if not wide_df.empty:
            wide_df = wide_df[[c for c in cols_order if c in wide_df.columns]]
        analytics["Item Price by Purchase Wide"] = wide_df
    else:
        analytics["Item Price by Purchase Wide"] = pd.DataFrame({
            "Note": ["No GRN rows with quantity > 0 and a valid unit rate. Map Unit (branch) for branch-wise rows."]
        })

    month_grp = po_dedup.groupby("YearMonth").agg(
        Total_Amount=("Amount", "sum"),
        Total_GRN_Value=("GRN_Value", "sum"),
        Total_Quantity=("Quantity", "sum"),
        Avg_Rate=("Rate", "mean"),
        PO_Count=("PO_Number", "nunique"),
    ).reset_index().sort_values("YearMonth")
    for c in ["Total_Amount", "Total_GRN_Value", "Total_Quantity", "Avg_Rate"]:
        if c in month_grp.columns:
            month_grp[c] = pd.to_numeric(month_grp[c], errors="coerce").round(2)
    analytics["Monthly_PO_Summary"] = month_grp
    _mpd_cols = [
        "YearMonth", "PO_Number", "Date", "Category", "Subcategory", "Unit",
        "Item", "Vendor", "Amount", "GRN_Value", "Quantity", "Rate", "Order_Type",
    ]
    _mpd = po_dedup[[c for c in _mpd_cols if c in po_dedup.columns]].copy()
    if not _mpd.empty:
        _mpd_sort = ["YearMonth", "PO_Number"] + [c for c in ["Date", "Item"] if c in _mpd.columns]
        _mpd = _mpd.sort_values(_mpd_sort, ascending=True)
        for c in ["Amount", "GRN_Value", "Quantity", "Rate"]:
            if c in _mpd.columns:
                _mpd[c] = pd.to_numeric(_mpd[c], errors="coerce").round(2)
    analytics["Monthly_PO_Detail"] = _mpd

    if col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"].astype(str).str.strip() != "").any():
        mu = po_dedup[po_dedup["Unit"].astype(str).str.strip() != ""].copy()
        month_unit_grp = mu.groupby(["YearMonth", "Unit"], sort=False).agg(
            Total_Amount=("Amount", "sum"),
            Total_GRN_Value=("GRN_Value", "sum"),
            Total_Quantity=("Quantity", "sum"),
            Avg_Rate=("Rate", "mean"),
            PO_Count=("PO_Number", "nunique"),
        ).reset_index()
        for c in ["Total_Amount", "Total_GRN_Value", "Total_Quantity", "Avg_Rate"]:
            if c in month_unit_grp.columns:
                month_unit_grp[c] = pd.to_numeric(month_unit_grp[c], errors="coerce").round(2)
        month_unit_grp["PO_Count"] = pd.to_numeric(month_unit_grp["PO_Count"], errors="coerce").fillna(0).astype(int)
        month_unit_grp = month_unit_grp.sort_values(["YearMonth", "Unit"], ascending=[True, True])
        month_unit_grp.insert(0, "S.No", range(1, len(month_unit_grp) + 1))
        analytics["Monthly_Unit_PO_Summary"] = month_unit_grp

        pv_amt = mu.pivot_table(
            index="YearMonth", columns="Unit", values="Amount", aggfunc="sum", fill_value=0
        ).sort_index()
        pv_amt = pv_amt.round(2)
        pv_amt["Total_Amount"] = pv_amt.sum(axis=1).round(2)
        analytics["Monthly_Unit_PO_Value_Matrix"] = pv_amt.reset_index()

        pv_cnt = mu.pivot_table(
            index="YearMonth", columns="Unit", values="PO_Number", aggfunc="count", fill_value=0
        ).sort_index().astype(int)
        pv_cnt["Total_POs"] = pv_cnt.sum(axis=1).astype(int)
        analytics["Monthly_Unit_PO_Count_Matrix"] = pv_cnt.reset_index()
    else:
        _mu_note = pd.DataFrame({
            "Note": [
                "Map Unit column for month × unit PO summary (amounts, counts, and matrices). "
                "Sheets: Monthly_Unit_PO_Summary, Monthly_Unit_PO_Value_Matrix, Monthly_Unit_PO_Count_Matrix."
            ],
        })
        analytics["Monthly_Unit_PO_Summary"] = _mu_note
        analytics["Monthly_Unit_PO_Value_Matrix"] = _mu_note.copy()
        analytics["Monthly_Unit_PO_Count_Matrix"] = _mu_note.copy()

    item_grp = po_dedup.groupby("Item").agg(
        Total_Amount=("Amount", "sum"),
        Total_Quantity=("Quantity", "sum"),
        Avg_Rate=("Rate", "mean"),
        PO_Count=("PO_Number", "nunique"),
    ).reset_index().sort_values("Total_Amount", ascending=False)
    analytics["Item_Wise"] = item_grp

    vendor_grp = po_dedup.groupby("Vendor").agg(
        Total_Amount=("Amount", "sum"),
        Total_Quantity=("Quantity", "sum"),
        Avg_Rate=("Rate", "mean"),
        PO_Count=("PO_Number", "nunique"),
    ).reset_index().sort_values("Total_Amount", ascending=False)
    analytics["Vendor_Wise"] = vendor_grp

    if col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"] != "").any():
        unit_grp = po_dedup.groupby("Unit").agg(
            Total_Amount=("Amount", "sum"),
            Total_GRN_Value=("GRN_Value", "sum"),
            Total_Quantity=("Quantity", "sum"),
            Avg_Rate=("Rate", "mean"),
            PO_Count=("PO_Number", "nunique"),
        ).reset_index().sort_values("Total_Amount", ascending=False)
        analytics["Unit_Wise"] = unit_grp

    if col_map.get("category") and "Category" in po_dedup.columns:
        cat_grp = po_dedup.groupby("Category").agg(
            Total_Amount=("Amount", "sum"),
            Total_Quantity=("Quantity", "sum"),
            Avg_Rate=("Rate", "mean"),
            PO_Count=("PO_Number", "nunique"),
        ).reset_index().sort_values("Total_Amount", ascending=False)
        analytics["Category_Wise"] = cat_grp

    if col_map.get("po_wo") and "Order_Type" in po_dedup.columns:
        po_wo_subset = po_dedup[po_dedup["Order_Type"] != ""]
        if po_wo_subset.empty:
            po_wo_grp = pd.DataFrame({
                "Order_Type": ["(No PO/WO data - check column mapping)"],
                "Count": [0],
                "Total_Value": [0.0],
                "Total_Quantity": [0.0],
                "Avg_Rate": [0.0],
            })
        else:
            po_wo_grp = po_wo_subset.groupby("Order_Type").agg(
                PO_WO_Count=("PO_Number", "nunique"),
                Total_Value=("Amount", "sum"),
                Total_Quantity=("Quantity", "sum"),
                Avg_Rate=("Rate", "mean"),
            ).reset_index().sort_values("Total_Value", ascending=False)
            po_wo_grp = po_wo_grp.rename(columns={"PO_WO_Count": "Count"})
        analytics["PO WO Count & Values"] = po_wo_grp
    else:
        analytics["PO WO Count & Values"] = pd.DataFrame({
            "Order_Type": ["Map PO/WO - Order Type column to see counts & values"],
            "Count": [0],
            "Total_Value": [0.0],
            "Total_Quantity": [0.0],
            "Avg_Rate": [0.0],
        })

    hv = po_dedup[po_dedup["Amount"] >= high_val].copy().sort_values("Amount", ascending=False)
    analytics["High_Value"] = hv

    ri = po_dedup.groupby(["Item", "YearMonth"]).agg(
        Total_Amount=("Amount", "sum"),
        Total_Quantity=("Quantity", "sum"),
        PO_Count=("PO_Number", "nunique"),
    ).reset_index()
    imc = ri.groupby("Item")["YearMonth"].nunique().reset_index(name="Distinct_Months")
    ri = ri.merge(imc, on="Item").query("Distinct_Months > 1").sort_values(["Distinct_Months", "Item", "YearMonth"], ascending=[False, True, True])
    analytics["Recurring_Items"] = ri

    rv = po_dedup.groupby(["Vendor", "YearMonth"]).agg(
        Total_Amount=("Amount", "sum"),
        Total_Quantity=("Quantity", "sum"),
        PO_Count=("PO_Number", "nunique"),
    ).reset_index()
    vmc = rv.groupby("Vendor")["YearMonth"].nunique().reset_index(name="Distinct_Months")
    rv = rv.merge(vmc, on="Vendor").query("Distinct_Months > 1").sort_values(["Distinct_Months", "Vendor", "YearMonth"], ascending=[False, True, True])
    analytics["Recurring_Vendors"] = rv

    if col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"] != "").any():
        ru = po_dedup.groupby(["Unit", "YearMonth"]).agg(
            Total_Amount=("Amount", "sum"),
            Total_Quantity=("Quantity", "sum"),
            PO_Count=("PO_Number", "nunique"),
        ).reset_index()
        umc = ru.groupby("Unit")["YearMonth"].nunique().reset_index(name="Distinct_Months")
        ru = ru.merge(umc, on="Unit").query("Distinct_Months > 1").sort_values(["Distinct_Months", "Unit", "YearMonth"], ascending=[False, True, True])
        analytics["Recurring_Units"] = ru

    cg = po_dedup.groupby("ContractType").agg(
        Total_Amount=("Amount", "sum"),
        Total_Quantity=("Quantity", "sum"),
        Avg_Rate=("Rate", "mean"),
        PO_Count=("PO_Number", "nunique"),
    ).reset_index().sort_values("Total_Amount", ascending=False)
    analytics["Rate_vs_NonRate"] = cg

    # ---- Master Summary + branch/category sheets (amounts in ₹ with 2 dp below) ----
    has_cat = col_map.get("category") and "Category" in po_dedup.columns and (po_dedup["Category"] != "").any()
    has_unit_cat = col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"] != "").any()

    # ---- GRN Value Unit-wise Month-wise: YearMonth (rows) × Unit (cols), values = GRN_Value ----
    if col_map.get("unit") and "Unit" in df.columns and (df["Unit"] != "").any():
        grn_unit_sub = df[(df["Unit"] != "") & (df["YearMonth"].notna())]
        if not grn_unit_sub.empty:
            grn_pivot = pd.pivot_table(
                grn_unit_sub, values="GRN_Value", index="YearMonth", columns="Unit",
                aggfunc="sum", fill_value=0, margins=True, margins_name="Total"
            ).sort_index()
            analytics["GRN Value Unit Month Wise"] = grn_pivot.astype(float).round(2)
        else:
            analytics["GRN Value Unit Month Wise"] = pd.DataFrame({
                "Note": ["Map Unit column and ensure data has Unit and Date for GRN values by unit and month."]
            })
    else:
        analytics["GRN Value Unit Month Wise"] = pd.DataFrame({
            "Note": ["Map Unit column to see GRN values unit-wise and month-wise."]
        })

    # ---- Category-wise Unit-wise: Category (rows) × Unit (cols), values in ₹ (2 dp) ----
    if has_cat and has_unit_cat:
        cat_unit_sub = po_dedup[(po_dedup["Category"] != "") & (po_dedup["Unit"] != "")]
        if not cat_unit_sub.empty:
            pivot_cu = pd.pivot_table(cat_unit_sub, values="Amount", index="Category", columns="Unit", aggfunc="sum", fill_value=0)
            pivot_cu["_Total"] = pivot_cu.sum(axis=1)
            pivot_cu = pivot_cu.sort_values("_Total", ascending=False).drop(columns=["_Total"])
            pivot_cu_r = pivot_cu.round(2)
            pivot_cu_r.columns = [f"{c} (₹)" for c in pivot_cu_r.columns]
            pivot_cu_r = pivot_cu_r.reset_index()
            pivot_cu_r.insert(0, "S.No", range(1, len(pivot_cu_r) + 1))
            analytics["Category-wise Unit-wise"] = pivot_cu_r
        else:
            analytics["Category-wise Unit-wise"] = pd.DataFrame({
                "Note": ["Map Category and Unit columns. Ensure data has both Category and Unit values."]
            })
    else:
        analytics["Category-wise Unit-wise"] = pd.DataFrame({
            "Note": ["Map both Category and Unit columns to see category-wise spending by unit (₹)."]
        })

    # ---- Subcategory-wise Unit-wise: Subcategory (rows) × Unit (cols), values in ₹ (2 dp) ----
    _sc = po_dedup["Subcategory"].astype(str).str.strip() if "Subcategory" in po_dedup.columns else pd.Series(dtype=str)
    has_subcat = (
        "Subcategory" in po_dedup.columns
        and ((_sc != "") & (~_sc.str.lower().isin(["nan", "none"]))).any()
    )
    if has_subcat and has_unit_cat:
        scu_sub = po_dedup[
            (po_dedup["Subcategory"].astype(str).str.strip() != "")
            & (~po_dedup["Subcategory"].astype(str).str.strip().str.lower().isin(["nan", "none"]))
            & (po_dedup["Unit"] != "")
        ]
        if not scu_sub.empty:
            pivot_scu = pd.pivot_table(
                scu_sub, values="Amount", index="Subcategory", columns="Unit", aggfunc="sum", fill_value=0
            )
            pivot_scu["_Total"] = pivot_scu.sum(axis=1)
            pivot_scu = pivot_scu.sort_values("_Total", ascending=False).drop(columns=["_Total"])
            pivot_scu_r = pivot_scu.round(2)
            pivot_scu_r.columns = [f"{c} (₹)" for c in pivot_scu_r.columns]
            pivot_scu_r = pivot_scu_r.reset_index()
            pivot_scu_r.insert(0, "S.No", range(1, len(pivot_scu_r) + 1))
            if "Category" in scu_sub.columns and (scu_sub["Category"].astype(str).str.strip() != "").any():
                cat_map = scu_sub.groupby("Subcategory", sort=False)["Category"].first()
                pivot_scu_r.insert(1, "Category", pivot_scu_r["Subcategory"].map(cat_map).fillna("").astype(str))
            analytics["Subcategory-wise Unit-wise"] = pivot_scu_r
        else:
            analytics["Subcategory-wise Unit-wise"] = pd.DataFrame({
                "Note": ["Subcategory and Unit are mapped but no rows have both populated."]
            })
    elif col_map.get("subcategory") and has_unit_cat:
        analytics["Subcategory-wise Unit-wise"] = pd.DataFrame({
            "Note": ["Subcategory column mapped but no non-empty subcategory values in purchase data."]
        })
    else:
        analytics["Subcategory-wise Unit-wise"] = pd.DataFrame({
            "Note": ["Map Subcategory and Unit columns to see subcategory-wise spending by unit (₹)."]
        })

    _sc_detail_cols = [
        "YearMonth", "PO_Number", "Date", "Category", "Subcategory", "Unit",
        "Item", "Vendor", "Amount", "GRN_Value", "Quantity", "Rate", "Order_Type",
    ]
    if has_subcat:
        _scd = po_dedup[
            (po_dedup["Subcategory"].astype(str).str.strip() != "")
            & (~po_dedup["Subcategory"].astype(str).str.strip().str.lower().isin(["nan", "none"]))
        ].copy()
        if not _scd.empty:
            _scd = _scd[[c for c in _sc_detail_cols if c in _scd.columns]].sort_values(
                ["Subcategory", "YearMonth", "Amount"],
                ascending=[True, True, False],
            )
            for c in ["Amount", "GRN_Value", "Quantity", "Rate"]:
                if c in _scd.columns:
                    _scd[c] = pd.to_numeric(_scd[c], errors="coerce").round(2)
            analytics["Subcategory_PO_Detail"] = _scd
        else:
            analytics["Subcategory_PO_Detail"] = pd.DataFrame({
                "Note": ["Subcategory is mapped but no rows have a non-empty subcategory value."]
            })
    else:
        analytics["Subcategory_PO_Detail"] = pd.DataFrame({
            "Note": ["Map Subcategory column for subcategory-wise PO line detail (amounts to 2 decimal places)."]
        })

    # ---- Subcategory × Unit × Item (aggregated PO lines, amounts in ₹) ----
    if has_subcat and has_unit_cat:
        sui = po_dedup[
            (po_dedup["Subcategory"].astype(str).str.strip() != "")
            & (~po_dedup["Subcategory"].astype(str).str.strip().str.lower().isin(["nan", "none"]))
            & (po_dedup["Unit"].astype(str).str.strip() != "")
            & (po_dedup["Item"].astype(str).str.strip() != "")
        ]
        if not sui.empty:
            agg_cols = {
                "Amount": ("Amount", "sum"),
                "GRN_Value": ("GRN_Value", "sum"),
                "Quantity": ("Quantity", "sum"),
                "PO_Count": ("PO_Number", "nunique"),
            }
            if "Category" in sui.columns:
                agg_cols["Category"] = ("Category", "first")
            grp_sui = sui.groupby(["Subcategory", "Unit", "Item"], as_index=False).agg(**agg_cols)
            if "Category" in grp_sui.columns:
                cols = ["Category", "Subcategory", "Unit", "Item"] + [
                    c for c in grp_sui.columns if c not in ("Category", "Subcategory", "Unit", "Item")
                ]
                grp_sui = grp_sui[cols]
            for c in ["Amount", "GRN_Value", "Quantity"]:
                if c in grp_sui.columns:
                    grp_sui[c] = pd.to_numeric(grp_sui[c], errors="coerce").fillna(0).round(2)
            grp_sui = grp_sui.sort_values("Amount", ascending=False).reset_index(drop=True)
            grp_sui.insert(0, "S.No", range(1, len(grp_sui) + 1))
            analytics["Subcategory_Unit_Item_Summary"] = grp_sui
        else:
            analytics["Subcategory_Unit_Item_Summary"] = pd.DataFrame({
                "Note": ["No rows with Subcategory, Unit, and Item together."]
            })
    else:
        analytics["Subcategory_Unit_Item_Summary"] = pd.DataFrame({
            "Note": ["Map Subcategory and Unit for subcategory × unit × item summary."]
        })

    # ---- Category × Subcategory × Unit (aggregated, amounts in ₹) ----
    if has_subcat and has_cat and has_unit_cat:
        csu = po_dedup[
            (po_dedup["Category"].astype(str).str.strip() != "")
            & (po_dedup["Subcategory"].astype(str).str.strip() != "")
            & (~po_dedup["Subcategory"].astype(str).str.strip().str.lower().isin(["nan", "none"]))
            & (po_dedup["Unit"].astype(str).str.strip() != "")
        ]
        if not csu.empty:
            grp_csu = csu.groupby(["Category", "Subcategory", "Unit"], as_index=False).agg(
                Amount=("Amount", "sum"),
                GRN_Value=("GRN_Value", "sum"),
                Quantity=("Quantity", "sum"),
                PO_Count=("PO_Number", "nunique"),
            )
            for c in ["Amount", "GRN_Value", "Quantity"]:
                grp_csu[c] = pd.to_numeric(grp_csu[c], errors="coerce").fillna(0).round(2)
            grp_csu = grp_csu.sort_values("Amount", ascending=False).reset_index(drop=True)
            grp_csu.insert(0, "S.No", range(1, len(grp_csu) + 1))
            analytics["Category_Subcategory_Unit_Summary"] = grp_csu
        else:
            analytics["Category_Subcategory_Unit_Summary"] = pd.DataFrame({
                "Note": ["No rows with Category, Subcategory, and Unit together."]
            })
    else:
        analytics["Category_Subcategory_Unit_Summary"] = pd.DataFrame({
            "Note": ["Map Category, Subcategory, and Unit for category × subcategory × unit summary."]
        })

    # ---- Cat vs Branch Compare + branch category ranking + item drivers ----
    _cat_branch_note = pd.DataFrame({
        "Note": ["Map Category and Unit (branch) for category vs branch comparison, rankings, and top items."]
    })
    if has_cat and has_unit_cat:
        sub_cb = po_dedup[(po_dedup["Category"] != "") & (po_dedup["Unit"] != "")]
        if not sub_cb.empty:
            pivot_amt = pd.pivot_table(
                sub_cb, values="Amount", index="Category", columns="Unit", aggfunc="sum", fill_value=0
            )
            pivot_amt["_row_tot"] = pivot_amt.sum(axis=1)
            pivot_amt = pivot_amt.sort_values("_row_tot", ascending=False).drop(columns=["_row_tot"])
            unit_names = [str(c) for c in pivot_amt.columns]
            leaders = []
            for _, row in pivot_amt.iterrows():
                s = row.astype(float).sort_values(ascending=False)
                top_u = s.index[0]
                top_v = float(s.iloc[0])
                if len(s) > 1:
                    sec_u = s.index[1]
                    sec_v = float(s.iloc[1])
                else:
                    sec_u, sec_v = "", 0.0
                row_sum = float(row.sum())
                pct_winner = round((top_v / row_sum * 100), 2) if row_sum > 0 else 0.0
                spread_amt = round(top_v - sec_v, 2) if sec_u else 0.0
                leaders.append({
                    "top_u": top_u,
                    "top_amt": round(top_v, 2),
                    "sec_u": sec_u if sec_u else "",
                    "sec_amt": round(sec_v, 2) if sec_u else None,
                    "spread_amt": spread_amt,
                    "pct_winner": pct_winner,
                })
            pivot_r = pivot_amt.round(2)
            pivot_r = pivot_r.rename(columns={u: f"{u} (₹)" for u in unit_names})
            out_cmp = pivot_r.reset_index()
            out_cmp.insert(0, "S.No", range(1, len(out_cmp) + 1))
            out_cmp["Highest_Unit"] = [L["top_u"] for L in leaders]
            out_cmp["Highest (₹)"] = [L["top_amt"] for L in leaders]
            out_cmp["2nd_Unit"] = [L["sec_u"] for L in leaders]
            out_cmp["2nd (₹)"] = [L["sec_amt"] for L in leaders]
            out_cmp["Spread 1st vs 2nd (₹)"] = [L["spread_amt"] for L in leaders]
            out_cmp["% of category on winner"] = [L["pct_winner"] for L in leaders]
            analytics["Cat vs Branch Compare"] = out_cmp

            bu = sub_cb.groupby(["Unit", "Category"], as_index=False).agg(Amount=("Amount", "sum"))
            bu["Amount (₹)"] = pd.to_numeric(bu["Amount"], errors="coerce").fillna(0).round(2)
            u_tot = bu.groupby("Unit")["Amount"].transform("sum")
            bu["% of branch spend"] = np.where(u_tot > 0, (bu["Amount"] / u_tot * 100).round(2), 0.0)
            bu["Rank"] = bu.groupby("Unit")["Amount"].rank(ascending=False, method="min")
            bu = bu.sort_values(["Unit", "Rank", "Category"], ascending=[True, True, True])
            br_rank = bu[["Unit", "Rank", "Category", "Amount (₹)", "% of branch spend"]].copy()
            br_rank = br_rank.rename(columns={"Unit": "Unit (branch)"})
            br_rank.insert(0, "#", range(1, len(br_rank) + 1))
            analytics["Branch Category Ranking"] = br_rank

            it = sub_cb.groupby(["Unit", "Category", "Item"], as_index=False).agg(
                Amount=("Amount", "sum"),
                PO_Count=("PO_Number", "nunique"),
            )
            it["Amount (₹)"] = pd.to_numeric(it["Amount"], errors="coerce").fillna(0).round(2)
            cu_tot = it.groupby(["Unit", "Category"])["Amount"].transform("sum")
            it["% of cat x unit"] = np.where(cu_tot > 0, (it["Amount"] / cu_tot * 100).round(2), 0.0)
            it["Rank"] = it.groupby(["Unit", "Category"])["Amount"].rank(ascending=False, method="min")
            it = it[it["Rank"] <= 10].sort_values(["Unit", "Category", "Rank"])
            it_out = it[
                ["Unit", "Category", "Rank", "Item", "Amount (₹)", "% of cat x unit", "PO_Count"]
            ].copy()
            it_out = it_out.rename(columns={"Unit": "Unit (branch)", "PO_Count": "PO count"})
            it_out.insert(0, "#", range(1, len(it_out) + 1))
            analytics["Items by Cat & Branch"] = it_out
        else:
            analytics["Cat vs Branch Compare"] = pd.DataFrame({
                "Note": ["No rows with both Category and Unit. Check mappings and data."]
            })
            analytics["Branch Category Ranking"] = analytics["Cat vs Branch Compare"].copy()
            analytics["Items by Cat & Branch"] = analytics["Cat vs Branch Compare"].copy()
    else:
        analytics["Cat vs Branch Compare"] = _cat_branch_note.copy()
        analytics["Branch Category Ranking"] = _cat_branch_note.copy()
        analytics["Items by Cat & Branch"] = _cat_branch_note.copy()

    # ---- Item x Unit apple-to-apple: same item name across all branches (PO count, Qty, Amount) ----
    if has_unit_cat:
        sub_iu = po_dedup[
            (po_dedup["Item"].astype(str).str.strip() != "") & (po_dedup["Unit"].astype(str).str.strip() != "")
        ].copy()
        sub_iu["Item"] = sub_iu["Item"].astype(str).str.strip()
        sub_iu["Unit"] = sub_iu["Unit"].astype(str).str.strip()
        if not sub_iu.empty:
            agg_iu = sub_iu.groupby(["Item", "Unit"], as_index=False).agg(
                PO_Count=("PO_Number", "nunique"),
                Quantity=("Quantity", "sum"),
                Amount=("Amount", "sum"),
            )
            units_sorted = sorted(agg_iu["Unit"].unique())
            pt_po = agg_iu.pivot_table(index="Item", columns="Unit", values="PO_Count", aggfunc="sum", fill_value=0)
            pt_qty = agg_iu.pivot_table(index="Item", columns="Unit", values="Quantity", aggfunc="sum", fill_value=0)
            pt_amt = agg_iu.pivot_table(index="Item", columns="Unit", values="Amount", aggfunc="sum", fill_value=0)
            idx = pt_amt.index.astype(str)
            # Index must match pivot rows or branch columns mis-align (all blank in Excel)
            out_iu = pd.DataFrame({"Item": idx}, index=pt_amt.index)
            if "Category" in sub_iu.columns:
                cat_first = sub_iu.groupby("Item", sort=False)["Category"].first()
                out_iu["Category"] = out_iu["Item"].map(cat_first).fillna("").astype(str).str.strip()
            else:
                out_iu["Category"] = ""
            for u in units_sorted:
                po_col = pt_po[u] if u in pt_po.columns else pd.Series(0.0, index=pt_amt.index)
                qty_col = pt_qty[u] if u in pt_qty.columns else pd.Series(0.0, index=pt_amt.index)
                amt_col = pt_amt[u] if u in pt_amt.columns else pd.Series(0.0, index=pt_amt.index)
                out_iu[f"{u} PO count"] = po_col.reindex(pt_amt.index).fillna(0).round(0).astype(np.int64)
                out_iu[f"{u} Qty"] = qty_col.reindex(pt_amt.index).fillna(0).round(2)
                out_iu[f"{u} Amount"] = amt_col.reindex(pt_amt.index).fillna(0).round(2)
            po_cols = [f"{u} PO count" for u in units_sorted]
            qty_cols = [f"{u} Qty" for u in units_sorted]
            amt_cols = [f"{u} Amount" for u in units_sorted]
            out_iu["Total PO count (all units)"] = out_iu[po_cols].sum(axis=1).astype(np.int64)
            out_iu["Total Qty (all units)"] = out_iu[qty_cols].sum(axis=1).round(2)
            out_iu["Total Amount (all units)"] = out_iu[amt_cols].sum(axis=1).round(2)
            out_iu = out_iu.sort_values("Total Amount (all units)", ascending=False).reset_index(drop=True)
            out_iu.insert(0, "S.No", range(1, len(out_iu) + 1))
            analytics["Item x Unit Apple Compare"] = out_iu
        else:
            analytics["Item x Unit Apple Compare"] = pd.DataFrame({
                "Note": ["No rows with both Item and Unit. Map Unit (branch) and ensure Item is populated."]
            })
    else:
        analytics["Item x Unit Apple Compare"] = pd.DataFrame({
            "Note": ["Map Unit (branch) column for apple-to-apple item comparison across branches (PO count, Qty, Amount)."]
        })

    def _fmt_month(ym):
        try:
            y, m = str(ym).split("-")
            mon = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][int(m)-1]
            return f"{mon}'{y[2:]}"
        except Exception:
            return str(ym)

    # ---- Maintenance and AMC Analysis: all units, all months, amounts in ₹ (2 dp) ----
    if has_cat and has_unit_cat:
        maint_mask = po_dedup["Category"].astype(str).str.upper().str.contains("MAINT|AMC", na=False)
        maint_sub = po_dedup[maint_mask & (po_dedup["Unit"] != "")]
        if not maint_sub.empty:
            maint_pivot = pd.pivot_table(maint_sub, values=["Amount", "GRN_Value"], index="YearMonth", columns="Unit",
                                         aggfunc="sum", fill_value=0, margins=True, margins_name="Total")
            if isinstance(maint_pivot.columns, pd.MultiIndex):
                units_m = sorted([c for c in maint_pivot["Amount"].columns if c != "Total"])
                cols_dict = {}
                for u in units_m:
                    cols_dict[f"{u} PO (₹)"] = pd.to_numeric(maint_pivot["Amount"][u], errors="coerce").fillna(0).round(2).values
                    cols_dict[f"{u} GRN (₹)"] = pd.to_numeric(maint_pivot["GRN_Value"][u], errors="coerce").fillna(0).round(2).values
                if "Total" in maint_pivot["Amount"].columns:
                    cols_dict["Total PO (₹)"] = pd.to_numeric(maint_pivot["Amount"]["Total"], errors="coerce").fillna(0).round(2).values
                    cols_dict["Total GRN (₹)"] = pd.to_numeric(maint_pivot["GRN_Value"]["Total"], errors="coerce").fillna(0).round(2).values
                maint_out = pd.DataFrame(cols_dict, index=maint_pivot.index)
            else:
                maint_out = maint_pivot.astype(float).round(2)
            maint_out = maint_out.reset_index()
            maint_out = maint_out.rename(columns={"YearMonth": "Month"})
            maint_out["Month"] = maint_out["Month"].apply(lambda x: _fmt_month(x) if pd.notna(x) and str(x) != "Total" else str(x))
            maint_out.insert(0, "#", range(1, len(maint_out) + 1))
            analytics["Maintenance AMC Analysis"] = maint_out
        else:
            analytics["Maintenance AMC Analysis"] = pd.DataFrame({
                "Note": ["No Maintenance/AMC category data. Map Category with values like 'Maint & AMC'."]
            })
    else:
        analytics["Maintenance AMC Analysis"] = pd.DataFrame({
            "Note": ["Map Category and Unit columns for Maintenance & AMC analysis."]
        })

    # ---- Subscription Analysis: month-wise, unit-wise, amounts in ₹ (2 dp) ----
    if has_cat and has_unit_cat:
        sub_mask = po_dedup["Category"].astype(str).str.upper().str.contains("SUBSCRIPTION|RENEWAL", na=False)
        sub_sub = po_dedup[sub_mask & (po_dedup["Unit"] != "")]
        if not sub_sub.empty:
            sub_pivot = pd.pivot_table(sub_sub, values=["Amount", "GRN_Value"], index="YearMonth", columns="Unit",
                                       aggfunc="sum", fill_value=0, margins=True, margins_name="Total")
            if isinstance(sub_pivot.columns, pd.MultiIndex):
                units_s = sorted([c for c in sub_pivot["Amount"].columns if c != "Total"])
                cols_dict = {}
                for u in units_s:
                    cols_dict[f"{u} PO (₹)"] = pd.to_numeric(sub_pivot["Amount"][u], errors="coerce").fillna(0).round(2).values
                    cols_dict[f"{u} GRN (₹)"] = pd.to_numeric(sub_pivot["GRN_Value"][u], errors="coerce").fillna(0).round(2).values
                if "Total" in sub_pivot["Amount"].columns:
                    cols_dict["Total PO (₹)"] = pd.to_numeric(sub_pivot["Amount"]["Total"], errors="coerce").fillna(0).round(2).values
                    cols_dict["Total GRN (₹)"] = pd.to_numeric(sub_pivot["GRN_Value"]["Total"], errors="coerce").fillna(0).round(2).values
                sub_out = pd.DataFrame(cols_dict, index=sub_pivot.index)
            else:
                sub_out = sub_pivot.astype(float).round(2)
            sub_out = sub_out.reset_index()
            sub_out = sub_out.rename(columns={"YearMonth": "Month"})
            sub_out["Month"] = sub_out["Month"].apply(lambda x: _fmt_month(x) if pd.notna(x) and str(x) != "Total" else str(x))
            sub_out.insert(0, "#", range(1, len(sub_out) + 1))
            analytics["Subscription Analysis"] = sub_out
        else:
            analytics["Subscription Analysis"] = pd.DataFrame({
                "Note": ["No Subscription category data. Map Category with values like 'Subscription & Renewals'."]
            })
    else:
        analytics["Subscription Analysis"] = pd.DataFrame({
            "Note": ["Map Category and Unit columns for Subscription analysis."]
        })

    # ---- Top 20 Items: Maint & AMC + Subscription & Renewals, unit-wise & month-wise ----
    if has_cat and has_unit_cat:
        parts = []
        for cat_pattern, cat_label in [("MAINT|AMC", "Maint & AMC"), ("SUBSCRIPTION|RENEWAL", "Subscription & Renewals")]:
            mask = po_dedup["Category"].astype(str).str.upper().str.contains(cat_pattern, na=False)
            sub = po_dedup[mask & (po_dedup["Unit"] != "") & (po_dedup["YearMonth"].notna())]
            if not sub.empty:
                item_totals = sub.groupby("Item")["Amount"].sum().nlargest(20)
                top_items = item_totals.index.tolist()
                detail = sub[sub["Item"].isin(top_items)].groupby(["Item", "Unit", "YearMonth"]).agg(
                    PO_Value=("Amount", "sum"),
                    GRN_Value=("GRN_Value", "sum"),
                ).reset_index()
                detail["Category"] = cat_label
                detail["Month"] = detail["YearMonth"].apply(lambda x: _fmt_month(x) if pd.notna(x) else "")
                detail = detail[["Category", "Item", "Unit", "Month", "PO_Value", "GRN_Value"]]
                detail["PO_Value"] = pd.to_numeric(detail["PO_Value"], errors="coerce").fillna(0).round(2)
                detail["GRN_Value"] = pd.to_numeric(detail["GRN_Value"], errors="coerce").fillna(0).round(2)
                detail = detail.rename(columns={"PO_Value": "PO Value (₹)", "GRN_Value": "GRN Value (₹)"})
                parts.append(detail)
        if parts:
            df_top20 = pd.concat(parts, ignore_index=True)
            df_top20.insert(0, "#", range(1, len(df_top20) + 1))
            analytics["Top 20 Maint AMC & Subscription"] = df_top20
        else:
            analytics["Top 20 Maint AMC & Subscription"] = pd.DataFrame({
                "Note": ["No data for Maint & AMC or Subscription & Renewals. Map Category column."]
            })
    else:
        analytics["Top 20 Maint AMC & Subscription"] = pd.DataFrame({
            "Note": ["Map Category and Unit columns for Top 20 items analysis."]
        })

    # ---- Top 15 AMC & Subscription (clubbed similar items) ----
    if has_cat:
        amc_sub_mask = po_dedup["Category"].astype(str).str.upper().str.contains("MAINT|AMC|SUBSCRIPTION|RENEWAL", na=False)
        amc_sub = po_dedup[amc_sub_mask]
        if not amc_sub.empty:
            _noise = r"\b(amc|annual|maintenance|contract|subscription|renewal|renewals)\b|\b(19|20)\d{2}\b"
            def _club_key(item):
                s = str(item).strip().lower()
                s = re.sub(_noise, " ", s, flags=re.I)
                tokens = [t for t in re.split(r"[\s\-_/]+", s) if len(t) > 1 and not t.isdigit()]
                return " ".join(tokens[:3]) if tokens else str(item).strip()[:50]
            amc_sub = amc_sub.copy()
            amc_sub["Club_Key"] = amc_sub["Item"].apply(_club_key)
            def _sample_items(ser):
                uniq = sorted({str(i).strip() for i in ser.dropna() if str(i).strip() and str(i).strip().lower() != "nan"})
                return " | ".join(uniq[:5])

            club_grp = amc_sub.groupby(["Club_Key", "Category"]).agg(
                Amount=("Amount", "sum"),
                PO_Count=("PO_Number", "nunique"),
                Items=("Item", _sample_items),
            ).reset_index()
            club_grp = club_grp.sort_values("Amount", ascending=False).head(15)
            club_grp["PO Value (₹)"] = pd.to_numeric(club_grp["Amount"], errors="coerce").fillna(0).round(2)
            club_grp = club_grp.rename(columns={"Club_Key": "Clubbed Item", "Items": "Sample Items", "PO_Count": "PO Count"})
            top15_cols = ["Clubbed Item", "Category", "PO Value (₹)", "PO Count", "Sample Items"]
            analytics["Top 15 AMC & Subscription (Clubbed)"] = club_grp[[c for c in top15_cols if c in club_grp.columns]].copy()
            analytics["Top 15 AMC & Subscription (Clubbed)"].insert(0, "#", range(1, len(analytics["Top 15 AMC & Subscription (Clubbed)"]) + 1))
        else:
            analytics["Top 15 AMC & Subscription (Clubbed)"] = pd.DataFrame({
                "Note": ["No AMC or Subscription category data. Map Category column."]
            })
    else:
        analytics["Top 15 AMC & Subscription (Clubbed)"] = pd.DataFrame({
            "Note": ["Map Category column for Top 15 AMC & Subscription (clubbed) analysis."]
        })

    # ---- PO WO Unit Wise: template with Units as columns, POs/WOs sub-cols, metrics as rows (₹, 2 dp) ----
    has_unit = col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"] != "").any()
    has_po_wo = col_map.get("po_wo") and "Order_Type" in po_dedup.columns and (po_dedup["Order_Type"] != "").any()
    if has_unit and has_po_wo:
        po_wo_sub = po_dedup[(po_dedup["Unit"] != "") & (po_dedup["Order_Type"] != "")]
        # Keep only PO and WO (exclude AMC etc. for this report, or include all - include PO and WO at minimum)
        po_wo_sub = po_wo_sub[po_wo_sub["Order_Type"].isin(["PO", "WO"])]
        if not po_wo_sub.empty:
            units = sorted(po_wo_sub["Unit"].unique())
            grp = po_wo_sub.groupby(["Unit", "Order_Type"])
            nmonths = po_wo_sub["YearMonth"].nunique()
            latest_month = po_wo_sub["YearMonth"].max() if "YearMonth" in po_wo_sub.columns else ""

            data = {}
            for u in units:
                for ot in ["PO", "WO"]:
                    key = (u, "POs" if ot == "PO" else "WOs")
                    sub = po_wo_sub[(po_wo_sub["Unit"] == u) & (po_wo_sub["Order_Type"] == ot)]
                    if sub.empty:
                        data[key] = {"count": 0, "amount": 0.0, "grn": 0.0, "month_val": 0.0}
                    else:
                        data[key] = {
                            "count": sub["PO_Number"].nunique(),
                            "amount": sub["Amount"].sum(),
                            "grn": sub["GRN_Value"].sum(),
                            "month_val": sub[sub["YearMonth"] == latest_month]["Amount"].sum() if latest_month else 0.0,
                        }

            rows = [
                ("1. Orders Count", "count"),
                ("2. Unit-wise Total Count", "count"),
                ("3. Unit-wise Order Value (₹)", "amount"),
                ("4. Monthly Avg of Order Value (₹)", "avg"),
                ("5. {} Month Order Value".format(latest_month or "Latest"), "month_val"),
                ("6. GRN Value (₹)", "grn"),
            ]
            col_tuples = [(u, "POs") for u in units] + [(u, "WOs") for u in units]
            # Reorder: each unit has POs then WOs
            col_tuples = [(u, t) for u in units for t in ("POs", "WOs")]
            result_data = []
            for label, metric in rows:
                row_vals = []
                for (u, t) in col_tuples:
                    ot = "PO" if t == "POs" else "WO"
                    d = data.get((u, t), {"count": 0, "amount": 0.0, "grn": 0.0, "month_val": 0.0})
                    if metric == "count":
                        row_vals.append(d["count"])
                    elif metric == "amount":
                        row_vals.append(round(float(d["amount"]), 2) if d["amount"] else 0.0)
                    elif metric == "avg":
                        avg = (d["amount"] / nmonths) if nmonths and d["amount"] else 0.0
                        row_vals.append(round(float(avg), 2))
                    elif metric == "month_val":
                        row_vals.append(round(float(d["month_val"]), 2) if d["month_val"] else 0.0)
                    elif metric == "grn":
                        row_vals.append(round(float(d["grn"]), 2) if d["grn"] else 0.0)
                result_data.append(row_vals)
            df_po_wo_unit = pd.DataFrame(
                result_data,
                index=[r[0] for r in rows],
                columns=pd.MultiIndex.from_tuples(col_tuples, names=["Unit", ""]),
            )
            # Row 2: Unit-wise Total Count = PO + WO for each unit (same in both sub-cols)
            for u in units:
                po_count = data.get((u, "POs"), {}).get("count", 0)
                wo_count = data.get((u, "WOs"), {}).get("count", 0)
                total = po_count + wo_count
                df_po_wo_unit.loc["2. Unit-wise Total Count", (u, "POs")] = total
                df_po_wo_unit.loc["2. Unit-wise Total Count", (u, "WOs")] = total
            # S.No and Metric as MultiIndex for row headers (matches template)
            df_po_wo_unit.index = pd.MultiIndex.from_tuples(
                [(i + 1, r[0]) for i, r in enumerate(rows)], names=["S.No", "Metric"]
            )
            analytics["PO WO Unit Wise"] = df_po_wo_unit
        else:
            analytics["PO WO Unit Wise"] = pd.DataFrame({
                "Note": ["Map Unit and PO/WO columns. Ensure data has PO and WO order types."]
            })
    else:
        analytics["PO WO Unit Wise"] = pd.DataFrame({
            "Note": ["Map both Unit and PO/WO - Order Type columns to see PO & WO unit-wise counts and values (₹)."]
        })

    # ---- Top 25 POs and Top 25 WOs by Product (combined by Item), side-by-side, values in ₹ ----
    if col_map.get("po_wo") and "Order_Type" in po_dedup.columns and (po_dedup["Order_Type"] != "").any():
        po_df = po_dedup[po_dedup["Order_Type"] == "PO"].groupby("Item").agg(PO_Value=("Amount", "sum"), PO_GRN=("GRN_Value", "sum")).reset_index()
        wo_df = po_dedup[po_dedup["Order_Type"] == "WO"].groupby("Item").agg(WO_Value=("Amount", "sum"), WO_GRN=("GRN_Value", "sum")).reset_index()
        po_top = po_df.nlargest(25, "PO_Value").reset_index(drop=True) if not po_df.empty else pd.DataFrame(columns=["Item", "PO_Value", "PO_GRN"])
        wo_top = wo_df.nlargest(25, "WO_Value").reset_index(drop=True) if not wo_df.empty else pd.DataFrame(columns=["Item", "WO_Value", "WO_GRN"])
        n = max(len(po_top), len(wo_top), 1)
        po_top = po_top.reindex(range(n)).fillna({"Item": "", "PO_Value": 0, "PO_GRN": 0})
        wo_top = wo_top.reindex(range(n)).fillna({"Item": "", "WO_Value": 0, "WO_GRN": 0})
        df_top = pd.DataFrame({
            "#": range(1, n + 1),
            "PO Product Name": po_top["Item"].values,
            "PO Value (₹)": pd.to_numeric(po_top["PO_Value"], errors="coerce").fillna(0).round(2),
            "PO GRN Value (₹)": pd.to_numeric(po_top["PO_GRN"], errors="coerce").fillna(0).round(2),
            "WO Product Name": wo_top["Item"].values,
            "WO Value (₹)": pd.to_numeric(wo_top["WO_Value"], errors="coerce").fillna(0).round(2),
            "WO GRN Value (₹)": pd.to_numeric(wo_top["WO_GRN"], errors="coerce").fillna(0).round(2),
        })
        if not po_top.empty or not wo_top.empty:
            analytics["Top 25 PO and WO"] = df_top
        else:
            analytics["Top 25 PO and WO"] = pd.DataFrame({
                "Note": ["Map PO/WO column. Ensure data has PO or WO order types."]
            })
    else:
        analytics["Top 25 PO and WO"] = pd.DataFrame({
            "Note": ["Map PO/WO - Order Type column to see top 25 products by PO and WO expenditure (₹)."]
        })

    # ---- Regularisation POs/WOs: invoice received before PO date, month-wise (₹, 2 dp) ----
    if "Is_Regularised" in po_dedup.columns:
        reg_po = po_dedup[po_dedup["Is_Regularised"]]
        reg_by_month = po_dedup.groupby("YearMonth").agg(
            Total_PO_Count=("PO_Number", "nunique"),
            Total_PO_Value=("Amount", "sum"),
        ).reset_index().sort_values("YearMonth")
        reg_counts = reg_po.groupby("YearMonth")["PO_Number"].nunique()
        reg_values = reg_po.groupby("YearMonth")["Amount"].sum()
        reg_by_month["Reg_PO_Count"] = reg_by_month["YearMonth"].map(reg_counts).fillna(0).astype(int)
        reg_by_month["Reg_PO_Value"] = reg_by_month["YearMonth"].map(reg_values).fillna(0)
        reg_by_month["Total_PO_Value (₹)"] = pd.to_numeric(reg_by_month["Total_PO_Value"], errors="coerce").fillna(0).round(2)
        reg_by_month["Reg_PO_Value (₹)"] = pd.to_numeric(reg_by_month["Reg_PO_Value"], errors="coerce").fillna(0).round(2)
        reg_df = reg_by_month[["YearMonth", "Total_PO_Count", "Total_PO_Value (₹)", "Reg_PO_Count", "Reg_PO_Value (₹)"]].copy()
        reg_df.columns = ["Month", "Total PO Count", "Total PO Value (₹)", "Regularised PO Count", "Reg PO Value (₹)"]
        reg_df.insert(0, "#", range(1, len(reg_df) + 1))
        def fmt_month(ym):
            try:
                y, m = str(ym).split("-")
                mon = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][int(m)-1]
                return f"{mon}'{y[2:]}"
            except Exception:
                return str(ym)
        reg_df["Month"] = reg_df["Month"].apply(fmt_month)
        analytics["Regularisation POs WOs"] = reg_df
    elif col_map.get("invoice_date"):
        analytics["Regularisation POs WOs"] = pd.DataFrame({
            "Note": ["No regularised POs found (invoice date >= PO date for all)."]
        })
    else:
        analytics["Regularisation POs WOs"] = pd.DataFrame({
            "Note": ["Map Invoice Date column to identify regularised POs/WOs (invoice received before PO date)."]
        })

    # ---- Insights: Unit & Category rankings, regularisation by unit ----
    insight_rows = []
    unit_reg_rank = None
    if col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"] != "").any():
        u_exp = po_dedup.groupby("Unit")["Amount"].sum().sort_values(ascending=False)
        if len(u_exp) > 0:
            insight_rows.append(("Highest expenditure unit", u_exp.index[0], f"{u_exp.iloc[0]:,.0f}"))
            insight_rows.append(("Lowest expenditure unit", u_exp.index[-1], f"{u_exp.iloc[-1]:,.0f}"))
        if "Is_Regularised" in po_dedup.columns:
            u_reg = po_dedup[po_dedup["Is_Regularised"]].groupby("Unit")["PO_Number"].nunique()
            all_units = [u for u in po_dedup["Unit"].dropna().unique() if u]
            u_reg = u_reg.reindex(all_units, fill_value=0).sort_values(ascending=False)
            if len(u_reg) > 0:
                u_reg = u_reg.sort_values(ascending=False)
                unit_reg_rank = u_reg.reset_index()
                unit_reg_rank.columns = ["Unit", "Regularised PO Count"]
                unit_reg_rank["Rank"] = range(1, len(unit_reg_rank) + 1)
                insight_rows.append(("Most regularisations (unit)", u_reg.index[0], str(int(u_reg.iloc[0]))))
    if col_map.get("category") and "Category" in po_dedup.columns and (po_dedup["Category"] != "").any():
        c_exp = po_dedup.groupby("Category")["Amount"].sum().sort_values(ascending=False)
        if len(c_exp) > 0:
            insight_rows.append(("Top spending category", c_exp.index[0], f"{c_exp.iloc[0]:,.0f}"))
    if insight_rows:
        df_insights = pd.DataFrame(insight_rows, columns=["Insight", "Value/Unit", "Amount or Count"])
        analytics["Insights"] = df_insights
        if unit_reg_rank is not None:
            analytics["Unit_Reg_Rank"] = unit_reg_rank
    else:
        analytics["Insights"] = pd.DataFrame({
            "Note": ["Map Unit and Category columns for insights. Map Invoice Date for regularisation insights."]
        })

    # ---- Expenditure Insights & Analysis: Why unit-wise variance, SEC vs SMJ (SEC bigger but SMJ higher spend?) ----
    if col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"] != "").any():
        u_agg = po_dedup.groupby("Unit").agg(
            Total_Spend=("Amount", "sum"),
            GRN_Value=("GRN_Value", "sum"),
            PO_Count=("PO_Number", "nunique"),
        ).reset_index()
        u_agg["Avg_PO_Value"] = (u_agg["Total_Spend"] / u_agg["PO_Count"]).replace([np.inf, -np.inf], 0).fillna(0)
        total_all = u_agg["Total_Spend"].sum()
        u_agg["Share_Pct"] = ((u_agg["Total_Spend"] / total_all) * 100).round(0) if total_all > 0 else 0
        u_agg = u_agg.sort_values("Total_Spend", ascending=False)
        u_agg["Total_Spend (₹)"] = pd.to_numeric(u_agg["Total_Spend"], errors="coerce").fillna(0).round(2)
        u_agg["GRN (₹)"] = pd.to_numeric(u_agg["GRN_Value"], errors="coerce").fillna(0).round(2)
        u_agg["Avg_PO (₹)"] = pd.to_numeric(u_agg["Avg_PO_Value"], errors="coerce").fillna(0).round(2)
        unit_comp = u_agg[["Unit", "Total_Spend (₹)", "PO_Count", "Avg_PO (₹)", "Share_Pct", "GRN (₹)"]]
        unit_comp.columns = ["Unit", "Total Spend (₹)", "PO Count", "Avg PO Value (₹)", "% of Total", "GRN Value (₹)"]
        insight_lines = [
            "EXPENDITURE INSIGHTS & ANALYSIS",
            "",
            "Unit-wise comparison: Higher spend can be due to (1) More POs, (2) Higher avg PO value, (3) Category mix.",
        ]
        if "SEC" in u_agg["Unit"].values and "SMJ" in u_agg["Unit"].values:
            sec_row = u_agg[u_agg["Unit"] == "SEC"].iloc[0]
            smj_row = u_agg[u_agg["Unit"] == "SMJ"].iloc[0]
            sec_spend, smj_spend = sec_row["Total_Spend"], smj_row["Total_Spend"]
            sec_po, smj_po = sec_row["PO_Count"], smj_row["PO_Count"]
            sec_avg, smj_avg = sec_row["Avg_PO_Value"], smj_row["Avg_PO_Value"]
            insight_lines.extend([
                "",
                "SEC vs SMJ ANALYSIS (SEC = larger hospital, SMJ = smaller):",
                f"- SEC Total Spend: ₹ {sec_spend:,.2f} | SMJ Total Spend: ₹ {smj_spend:,.2f}",
                f"- SEC PO Count: {int(sec_po)} | SMJ PO Count: {int(smj_po)}",
                f"- SEC Avg PO Value: ₹ {sec_avg:,.2f} | SMJ Avg PO Value: ₹ {smj_avg:,.2f}",
                "",
                "Possible reasons SMJ expenditure exceeds or approaches SEC despite smaller size:",
                "1. SMJ may have higher avg PO value (fewer but larger orders)",
                "2. SMJ may have different category mix (more high-value categories)",
                "3. SEC may process more small-value POs; SMJ fewer but larger ones",
                "4. Upload patient data (IP/OP) to see spend-per-patient; SMJ could have higher cost per admission",
                "5. Seasonal or project-based spikes in SMJ during the period",
            ])
            if patient_df is not None and patient_col_map and col_map.get("unit"):
                try:
                    pt = patient_df.copy()
                    m_series = pt[patient_col_map["month"]]
                    pt["YearMonth"] = pd.to_datetime(m_series, errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
                    pt["Unit"] = pt[patient_col_map["unit"]].astype(str).str.strip()
                    if patient_col_map.get("unit_mapping"):
                        mapping = {}
                        for part in str(patient_col_map["unit_mapping"]).split(","):
                            part = part.strip()
                            if "=" in part:
                                loc, code = part.split("=", 1)
                                mapping[loc.strip()] = code.strip()
                                mapping[loc.strip().upper()] = code.strip()
                        pt["Unit"] = pt["Unit"].replace(mapping)
                    ip_col = patient_col_map.get("ip")
                    op_col = patient_col_map.get("op")
                    pt["IP"] = pd.to_numeric(pt[ip_col], errors="coerce").fillna(0) if ip_col else 0
                    pt["OP"] = pd.to_numeric(pt[op_col], errors="coerce").fillna(0) if op_col else 0
                    pt_agg = pt.groupby("Unit").agg(IP=("IP", "sum"), OP=("OP", "sum")).reset_index()
                    spend_by_unit = po_dedup.groupby("Unit")["Amount"].sum().reset_index()
                    mrg = spend_by_unit.merge(pt_agg, on="Unit", how="inner")
                    mrg["Spend_per_100_IP"] = np.where(mrg["IP"] > 0, (mrg["Amount"] / (mrg["IP"] / 100)).round(0), 0)
                    mrg["Spend_per_1000_OP"] = np.where(mrg["OP"] > 0, (mrg["Amount"] / (mrg["OP"] / 1000)).round(0), 0)
                    for _, r in mrg[(mrg["Unit"].isin(["SEC", "SMJ"]))].iterrows():
                        insight_lines.append(f"- {r['Unit']} Spend per 100 IP: {r['Spend_per_100_IP']:,.0f} | per 1000 OP: {r['Spend_per_1000_OP']:,.0f}")
                except Exception:
                    pass
        else:
            insight_lines.extend(["", "Upload patient data for spend-per-patient comparison (explains variance by volume)."])
        df_insight = pd.DataFrame({"Insight / Analysis": insight_lines})
        df_sep = pd.DataFrame({"Insight / Analysis": ["--- Unit-wise Comparison ---"]})
        df_full = pd.concat([df_insight, df_sep, unit_comp], axis=0, ignore_index=True)
        if col_map.get("category") and "Category" in po_dedup.columns and (po_dedup["Category"] != "").any():
            cu = po_dedup[(po_dedup["Unit"] != "") & (po_dedup["Category"] != "")].groupby(["Unit", "Category"])["Amount"].sum().unstack(fill_value=0)
            cu_pct = cu.div(cu.sum(axis=1), axis=0) * 100
            cat_by_unit = cu_pct.round(0).reset_index()
            df_cat_sep = pd.DataFrame({"Insight / Analysis": ["--- Category Mix (% of spend by Unit) ---"]})
            df_full = pd.concat([df_full, df_cat_sep, cat_by_unit], axis=0, ignore_index=True)
        df_full = df_full.fillna("")
        analytics["Expenditure Insights Analysis"] = df_full
    else:
        analytics["Expenditure Insights Analysis"] = pd.DataFrame({
            "Note": ["Map Unit column for expenditure insights and SEC vs SMJ analysis."]
        })

    # ---- Spend vs Patient Volume (when patient data uploaded) ----
    if patient_df is not None and patient_col_map and col_map.get("unit") and col_map.get("category"):
        try:
            pt = patient_df.copy()
            m_series = pt[patient_col_map["month"]]
            pt["YearMonth"] = pd.to_datetime(m_series, errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
            pt["Unit"] = pt[patient_col_map["unit"]].astype(str).str.strip()
            unit_map_str = patient_col_map.get("unit_mapping")
            if unit_map_str:
                mapping = {}
                for part in unit_map_str.split(","):
                    part = part.strip()
                    if "=" in part:
                        loc, code = part.split("=", 1)
                        loc, code = loc.strip(), code.strip()
                        mapping[loc] = code
                        mapping[loc.upper()] = code
                        mapping[loc.title()] = code
                pt["Unit"] = pt["Unit"].replace(mapping)
            ip_col = patient_col_map.get("ip")
            op_col = patient_col_map.get("op")
            pt["IP"] = pd.to_numeric(pt[ip_col], errors="coerce").fillna(0) if ip_col else pd.Series(0, index=pt.index)
            pt["OP"] = pd.to_numeric(pt[op_col], errors="coerce").fillna(0) if op_col else pd.Series(0, index=pt.index)
            pt["Total_Patients"] = pt["IP"] + pt["OP"]
            pt_agg = pt.groupby(["YearMonth", "Unit"]).agg(IP_Admissions=("IP", "sum"), OP_Consultations=("OP", "sum"), Total_Patients=("Total_Patients", "sum")).reset_index()
            _pex = patient_col_map.get("exclude_category")
            _pob = po_dedup[(po_dedup["Category"] != "") & (po_dedup["Unit"] != "")]
            if _pex and "Category" in _pob.columns:
                _pob = _pob[_pob["Category"] != _pex]
            spend_cat_unit = _pob.groupby(["YearMonth", "Unit", "Category"])["Amount"].sum().reset_index()
            spend_cat_unit["Unit"] = spend_cat_unit["Unit"].astype(str).str.strip()
            spend_cat_unit = spend_cat_unit.merge(pt_agg, on=["YearMonth", "Unit"], how="left").fillna(0)
            spend_cat_unit["Amount"] = pd.to_numeric(spend_cat_unit["Amount"], errors="coerce").fillna(0).round(2)
            _meta_sv = spend_cat_unit["Category"].apply(lambda c: _patient_category_ip_op_meta(c, patient_col_map))
            spend_cat_unit["IP_Impact_On_Patient"] = _meta_sv.apply(lambda m: m["ip_label"])
            spend_cat_unit["OP_Impact_On_Patient"] = _meta_sv.apply(lambda m: m["op_label"])
            spend_cat_unit["Amount_IP_Direct"] = (spend_cat_unit["Amount"] * _meta_sv.apply(lambda m: m["ip_frac"])).round(2)
            spend_cat_unit["Amount_IP_Indirect"] = (spend_cat_unit["Amount"] - spend_cat_unit["Amount_IP_Direct"]).round(2)
            spend_cat_unit["Amount_OP_Direct"] = (spend_cat_unit["Amount"] * _meta_sv.apply(lambda m: m["op_frac"])).round(2)
            spend_cat_unit["Amount_OP_Indirect"] = (spend_cat_unit["Amount"] - spend_cat_unit["Amount_OP_Direct"]).round(2)
            spend_cat_unit["IP_Direct_Impact_Pct"] = _meta_sv.apply(lambda m: m["ip_direct_impact_pct"])
            spend_cat_unit["OP_Direct_Impact_Pct"] = _meta_sv.apply(lambda m: m["op_direct_impact_pct"])
            spend_cat_unit["Spend_per_100_IP"] = np.where(spend_cat_unit["IP_Admissions"] > 0,
                (spend_cat_unit["Amount"] / (spend_cat_unit["IP_Admissions"] / 100)).round(0), 0)
            spend_cat_unit["Spend_per_1000_OP"] = np.where(spend_cat_unit["OP_Consultations"] > 0,
                (spend_cat_unit["Amount"] / (spend_cat_unit["OP_Consultations"] / 1000)).round(0), 0)
            spend_cat_unit["Spend_per_Patient"] = np.where(spend_cat_unit["Total_Patients"] > 0,
                (spend_cat_unit["Amount"] / spend_cat_unit["Total_Patients"]).round(2), 0)
            _sv_cols = [
                "YearMonth", "Unit", "Category", "IP_Impact_On_Patient", "OP_Impact_On_Patient",
                "IP_Direct_Impact_Pct", "OP_Direct_Impact_Pct",
                "Amount", "Amount_IP_Direct", "Amount_IP_Indirect", "Amount_OP_Direct", "Amount_OP_Indirect",
                "IP_Admissions", "OP_Consultations", "Total_Patients",
                "Spend_per_Patient", "Spend_per_100_IP", "Spend_per_1000_OP",
            ]
            analytics["Spend vs Patient Volume"] = spend_cat_unit[_sv_cols]
        except Exception as e:
            analytics["Spend vs Patient Volume"] = pd.DataFrame({"Note": [f"Could not merge patient data: {str(e)[:80]}"]})
    elif patient_df is not None and patient_col_map:
        analytics["Spend vs Patient Volume"] = pd.DataFrame({
            "Note": ["Map Unit and Category in purchase data for spend vs patient impact analysis."]
        })

    if patient_df is not None and patient_col_map and col_map.get("unit"):
        try:
            pt2 = patient_df.copy()
            m2 = pt2[patient_col_map["month"]]
            pt2["YearMonth"] = pd.to_datetime(m2, errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
            pt2["Unit"] = pt2[patient_col_map["unit"]].astype(str).str.strip()
            um2 = patient_col_map.get("unit_mapping")
            if um2:
                mp2 = {}
                for part in um2.split(","):
                    part = part.strip()
                    if "=" in part:
                        loc, code = part.split("=", 1)
                        loc, code = loc.strip(), code.strip()
                        mp2[loc] = code
                        mp2[loc.upper()] = code
                        mp2[loc.title()] = code
                pt2["Unit"] = pt2["Unit"].replace(mp2)
            ipc = patient_col_map.get("ip")
            opc = patient_col_map.get("op")
            pt2["IP"] = pd.to_numeric(pt2[ipc], errors="coerce").fillna(0) if ipc else pd.Series(0, index=pt2.index)
            pt2["OP"] = pd.to_numeric(pt2[opc], errors="coerce").fillna(0) if opc else pd.Series(0, index=pt2.index)
            pt2["Total_Patients"] = pt2["IP"] + pt2["OP"]
            pt_agg2 = pt2.groupby(["YearMonth", "Unit"]).agg(
                IP_Admissions=("IP", "sum"),
                OP_Consultations=("OP", "sum"),
                Total_Patients=("Total_Patients", "sum"),
            ).reset_index()
            _pex2 = patient_col_map.get("exclude_category")
            po_b = po_dedup[po_dedup["Unit"].astype(str).str.strip() != ""].copy()
            if _pex2 and "Category" in po_b.columns:
                po_b = po_b[po_b["Category"] != _pex2]
            sp_mu = po_b.groupby(["YearMonth", "Unit"], sort=False).agg(
                Total_PO_Value=("Amount", "sum"),
                PO_Count=("PO_Number", "nunique"),
            ).reset_index()
            sp_mu["Unit"] = sp_mu["Unit"].astype(str).str.strip()
            ppt = pt_agg2.merge(sp_mu, on=["YearMonth", "Unit"], how="outer").fillna(0)
            ppt["Total_PO_Value"] = pd.to_numeric(ppt["Total_PO_Value"], errors="coerce").fillna(0).round(2)
            ppt["PO_Count"] = pd.to_numeric(ppt["PO_Count"], errors="coerce").fillna(0).astype(int)
            ppt["PO_Value_Per_IP"] = np.where(
                ppt["IP_Admissions"] > 0, (ppt["Total_PO_Value"] / ppt["IP_Admissions"]).round(2), 0.0)
            ppt["PO_Value_Per_OP"] = np.where(
                ppt["OP_Consultations"] > 0, (ppt["Total_PO_Value"] / ppt["OP_Consultations"]).round(2), 0.0)
            ppt["PO_Value_Per_Total_Patient"] = np.where(
                ppt["Total_Patients"] > 0, (ppt["Total_PO_Value"] / ppt["Total_Patients"]).round(2), 0.0)
            ppt = ppt.sort_values(["YearMonth", "Unit"], ascending=[True, True])
            ppt.insert(0, "S.No", range(1, len(ppt) + 1))
            sip, sop, stp = float(ppt["IP_Admissions"].sum()), float(ppt["OP_Consultations"].sum()), float(ppt["Total_Patients"].sum())
            tpo = float(ppt["Total_PO_Value"].sum())
            tot_row = {
                "S.No": "",
                "YearMonth": "ALL",
                "Unit": "ALL",
                "IP_Admissions": sip,
                "OP_Consultations": sop,
                "Total_Patients": stp,
                "Total_PO_Value": round(tpo, 2),
                "PO_Count": int(ppt["PO_Count"].sum()),
                "PO_Value_Per_IP": round(tpo / sip, 2) if sip > 0 else 0.0,
                "PO_Value_Per_OP": round(tpo / sop, 2) if sop > 0 else 0.0,
                "PO_Value_Per_Total_Patient": round(tpo / stp, 2) if stp > 0 else 0.0,
            }
            analytics["Patient_PO_Per_Patient_Summary"] = pd.concat([ppt, pd.DataFrame([tot_row])], ignore_index=True)
        except Exception as e:
            analytics["Patient_PO_Per_Patient_Summary"] = pd.DataFrame({
                "Note": [f"Could not build patient PO per-head summary: {str(e)[:100]}"],
            })
    else:
        analytics["Patient_PO_Per_Patient_Summary"] = pd.DataFrame({
            "Note": ["Upload patient data, map Month/Unit/IP or OP, and map Unit in purchase data for PO value per IP, OP, and total patient."],
        })

    analytics.update(_build_item_unit_coverage_sheets(po_dedup, col_map))
    analytics.update(_build_central_procurement_sheets(po_dedup, col_map, consumption_raw, consumption_col_map))
    analytics.update(_build_amc_sub_inventory_expenditure(po_dedup, col_map, consumption_raw, consumption_col_map))

    analytics.update(
        build_executive_management_review(
            po_dedup, col_map, patient_df=patient_df, patient_col_map=patient_col_map
        )
    )

    master_summary = build_master_summary_sheet(po_dedup, df, col_map, grn_upload_deduped=grn_upload_deduped)
    return {"Master Summary": master_summary, **analytics}


PATIENT_EXP_PER_HEAD = 375  # ₹ per patient for expected patient-linked expenditure


def build_deep_impact_analytics(po_dedup: pd.DataFrame, col_map: dict,
                                patient_df: pd.DataFrame = None, patient_col_map: dict = None) -> dict:
    """
    Power BI / Tableau style: Why does HTC have fewer patients but Medical Stationery / 
    other categories consume more? Unit comparison, category intensity, item-level drivers.
    """
    out = {}
    has_cat = col_map.get("category") and "Category" in po_dedup.columns and (po_dedup["Category"] != "").any()
    has_unit = col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"] != "").any()

    if not (patient_df is not None and patient_col_map and has_unit):
        out["Deep Impact Note"] = pd.DataFrame({
            "Note": ["Upload patient data (IP & OP by Unit) and map Unit column for Deep Impact analytics."]
        })
        return out

    try:
        pt = patient_df.copy()
        m_series = pt[patient_col_map["month"]]
        pt["YearMonth"] = pd.to_datetime(m_series, errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
        pt["Unit"] = pt[patient_col_map["unit"]].astype(str).str.strip()
        if patient_col_map.get("unit_mapping"):
            mapping = {}
            for part in str(patient_col_map["unit_mapping"]).split(","):
                part = part.strip()
                if "=" in part:
                    loc, code = part.split("=", 1)
                    mapping[loc.strip()] = code.strip()
                    mapping[loc.strip().upper()] = code.strip()
            pt["Unit"] = pt["Unit"].replace(mapping)
        ip_col = patient_col_map.get("ip")
        op_col = patient_col_map.get("op")
        pt["IP"] = pd.to_numeric(pt[ip_col], errors="coerce").fillna(0) if ip_col else 0
        pt["OP"] = pd.to_numeric(pt[op_col], errors="coerce").fillna(0) if op_col else 0
        pt["Total_Patients"] = pt["IP"] + pt["OP"]
        pt_agg = pt.groupby("Unit").agg(
            IP_Admissions=("IP", "sum"),
            OP_Consultations=("OP", "sum"),
            Total_Patients=("Total_Patients", "sum"),
        ).reset_index()
        pt_agg = pt_agg[pt_agg["Unit"].str.strip() != ""]

        exclude_cat = patient_col_map.get("exclude_category") if has_cat else None
        po_use = po_dedup[po_dedup["Category"] != exclude_cat].copy() if (exclude_cat and has_cat) else po_dedup

        spend_unit = po_use[po_use["Unit"] != ""].groupby("Unit").agg(
            Total_Spend=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
        ).reset_index()

        unit_merge = pt_agg.merge(spend_unit, on="Unit", how="inner")
        unit_merge["Spend_per_100_IP"] = np.where(
            unit_merge["IP_Admissions"] > 0,
            (unit_merge["Total_Spend"] / (unit_merge["IP_Admissions"] / 100)).round(0), 0
        )
        unit_merge["Spend_per_1000_OP"] = np.where(
            unit_merge["OP_Consultations"] > 0,
            (unit_merge["Total_Spend"] / (unit_merge["OP_Consultations"] / 1000)).round(0), 0
        )
        unit_merge["Spend_per_Patient"] = np.where(
            unit_merge["Total_Patients"] > 0,
            (unit_merge["Total_Spend"] / unit_merge["Total_Patients"]).round(0), 0
        )
        unit_merge["Total_Spend (₹)"] = pd.to_numeric(unit_merge["Total_Spend"], errors="coerce").fillna(0).round(2)
        unit_merge = unit_merge.sort_values("Total_Spend", ascending=False)
        spend_cat_unit = None

        out["Unit Patient vs Spend"] = unit_merge[[
            "Unit", "IP_Admissions", "OP_Consultations", "Total_Patients",
            "Total_Spend (₹)", "PO_Count", "Spend_per_100_IP", "Spend_per_1000_OP", "Spend_per_Patient"
        ]].rename(columns={
            "IP_Admissions": "IP",
            "OP_Consultations": "OP",
        })

        # Patient totals summary + cross verification
        pt_summary = pt_agg.copy()
        pt_summary["Total_IP"] = pt_summary["IP_Admissions"]
        pt_summary["Total_OP"] = pt_summary["OP_Consultations"]
        pt_summary["% of Total IP"] = np.where(pt_summary["IP_Admissions"].sum() > 0,
            (pt_summary["IP_Admissions"] / pt_summary["IP_Admissions"].sum() * 100).round(0), 0)
        pt_summary["% of Total OP"] = np.where(pt_summary["OP_Consultations"].sum() > 0,
            (pt_summary["OP_Consultations"] / pt_summary["OP_Consultations"].sum() * 100).round(0), 0)
        pt_summary = pt_summary.sort_values("Total_Patients", ascending=False)
        out["Patient Totals Unit Wise"] = pt_summary[["Unit", "Total_IP", "Total_OP", "Total_Patients", "% of Total IP", "% of Total OP"]].rename(
            columns={"Total_IP": "IP", "Total_OP": "OP"}
        )
        tot_ip, tot_op = pt_summary["IP_Admissions"].sum(), pt_summary["OP_Consultations"].sum()
        verif_rows = [
            {"Check": "Sum of Unit IP", "Value": int(tot_ip), "Status": "OK"},
            {"Check": "Sum of Unit OP", "Value": int(tot_op), "Status": "OK"},
            {"Check": "Units with data", "Value": len(pt_summary), "Status": "OK" if len(pt_summary) > 0 else "Check"},
        ]
        pt_by_month = pt.groupby(["YearMonth", "Unit"]).agg(IP=("IP", "sum"), OP=("OP", "sum")).reset_index()
        missing_months = pt_by_month.groupby("Unit")["YearMonth"].count()
        expected_months = pt["YearMonth"].nunique()
        for u in pt_summary["Unit"]:
            mcnt = missing_months.get(u, 0)
            if mcnt < expected_months:
                verif_rows.append({"Check": f"{u} missing months", "Value": f"{mcnt}/{expected_months}", "Status": "Review"})
        out["Patient Verification"] = pd.DataFrame(verif_rows)

        # Benchmark: median across ALL units (not SEC-specific)
        bench_spend_ip = unit_merge["Spend_per_100_IP"].median()
        bench_spend_op = unit_merge["Spend_per_1000_OP"].median()
        bench_unit = "Median (all units)"

        if has_cat:
            spend_cat_unit = po_use[(po_use["Category"] != "") & (po_use["Unit"] != "")].groupby(
                ["Category", "Unit"]
            ).agg(Amount=("Amount", "sum")).reset_index()
            spend_cat_unit = spend_cat_unit.merge(
                pt_agg.rename(columns={"Unit": "Unit"}),
                on="Unit", how="left"
            ).fillna(0)
            spend_cat_unit["Spend_per_100_IP"] = np.where(
                spend_cat_unit["IP_Admissions"] > 0,
                (spend_cat_unit["Amount"] / (spend_cat_unit["IP_Admissions"] / 100)).round(0), 0
            )
            spend_cat_unit["Spend_per_1000_OP"] = np.where(
                spend_cat_unit["OP_Consultations"] > 0,
                (spend_cat_unit["Amount"] / (spend_cat_unit["OP_Consultations"] / 1000)).round(0), 0
            )
            spend_cat_unit["Spend_per_Patient"] = np.where(
                spend_cat_unit["Total_Patients"] > 0,
                (spend_cat_unit["Amount"] / spend_cat_unit["Total_Patients"]).round(0), 0
            )

            # Benchmark: median spend/100 IP per category across all units
            cat_median = spend_cat_unit.groupby("Category")["Spend_per_100_IP"].median().to_dict()
            rows = []
            for _, r in spend_cat_unit.iterrows():
                med_ip = cat_median.get(r["Category"], 0) or 1
                ratio_ip = (r["Spend_per_100_IP"] / med_ip) if med_ip > 0 else 0
                rows.append({
                    "Category": r["Category"],
                    "Unit": r["Unit"],
                    "Spend (₹)": round(float(r["Amount"]), 2),
                    "IP": int(r["IP_Admissions"]),
                    "OP": int(r["OP_Consultations"]),
                    "Spend/100 IP": int(r["Spend_per_100_IP"]),
                    "Spend/1000 OP": int(r["Spend_per_1000_OP"]),
                    "vs Median (ratio)": round(ratio_ip, 0) if ratio_ip else "",
                    "Impact": "Higher consumption" if ratio_ip > 1.1 else ("Lower" if ratio_ip and ratio_ip < 0.9 else "Similar"),
                })
            df_cat = pd.DataFrame(rows)
            out["Category Unit Spend Per Patient"] = df_cat

            # Item-level drivers: compare each unit vs median of ALL units for that item
            item_unit = po_use[(po_use["Category"] != "") & (po_use["Unit"] != "")].groupby(
                ["Category", "Item", "Unit"]
            ).agg(Amount=("Amount", "sum")).reset_index()
            item_unit = item_unit.merge(pt_agg, on="Unit", how="left").fillna(0)
            item_unit["Spend_per_Patient"] = np.where(
                item_unit["Total_Patients"] > 0,
                (item_unit["Amount"] / item_unit["Total_Patients"]).round(0), 0
            )
            item_median = item_unit.groupby(["Category", "Item"])["Spend_per_Patient"].median().reset_index()
            item_median = item_median.rename(columns={"Spend_per_Patient": "Median_Spend_Per_Patient"})
            item_compare = item_unit.merge(item_median, on=["Category", "Item"], how="inner")
            item_compare["Ratio"] = np.where(
                item_compare["Median_Spend_Per_Patient"] > 0,
                (item_compare["Spend_per_Patient"] / item_compare["Median_Spend_Per_Patient"]).round(0), 0
            )
            drivers = item_compare[item_compare["Ratio"] > 1.2].sort_values("Ratio", ascending=False).head(50)
            drivers["Spend (₹)"] = pd.to_numeric(drivers["Amount"], errors="coerce").fillna(0).round(2)
            drivers = drivers[["Unit", "Category", "Item", "Spend (₹)", "Spend_per_Patient", "Median_Spend_Per_Patient", "Ratio"]]
            drivers = drivers.rename(columns={
                "Spend_per_Patient": "Unit Spend/Patient",
                "Median_Spend_Per_Patient": "Median Spend/Patient",
                "Ratio": "Ratio vs Median",
            })
            out["Item Impact Drivers"] = drivers

            # Summary: Why any unit consumes more vs all others (compare to total/median)
            high_impact = df_cat[df_cat["Impact"] == "Higher consumption"]
            tot_pat_all = unit_merge["Total_Patients"].sum()
            tot_spend_all = unit_merge["Total_Spend"].sum()
            if not high_impact.empty:
                summary_rows = []
                for unit in high_impact["Unit"].unique():
                    u_data = unit_merge[unit_merge["Unit"] == unit]
                    if u_data.empty:
                        continue
                    u_pat = u_data["Total_Patients"].iloc[0]
                    u_spend = u_data["Total_Spend"].iloc[0]
                    pct_pat = (u_pat / tot_pat_all * 100) if tot_pat_all > 0 else 0
                    pct_spend = (u_spend / tot_spend_all * 100) if tot_spend_all > 0 else 0
                    cats_high = high_impact[high_impact["Unit"] == unit]["Category"].tolist()
                    summary_rows.append({
                        "Unit": unit,
                        "% of Total Patients": round(pct_pat, 0),
                        "% of Total Spend": round(pct_spend, 0),
                        "Spend > Patient share?": "Yes" if pct_spend > pct_pat + 5 else "No",
                        "Categories with higher consumption": ", ".join(cats_high[:5]) + ("..." if len(cats_high) > 5 else ""),
                    })
                if summary_rows:
                    out["Why Unit Consumes More"] = pd.DataFrame(summary_rows)
            else:
                out["Why Unit Consumes More"] = pd.DataFrame({
                    "Note": ["No unit has significantly higher consumption per patient vs median (all units)."]
                })

            # Direct vs Indirect — IP (admissions) vs OP (consultations) category keyword maps
            sub_cat = po_use[(po_use["Category"] != "") & (po_use["Unit"] != "")].copy()
            _pmeta = sub_cat["Category"].apply(lambda c: _patient_category_ip_op_meta(c, patient_col_map))
            sub_cat["IP_Impact_On_Patient"] = _pmeta.apply(lambda m: m["ip_label"])
            sub_cat["OP_Impact_On_Patient"] = _pmeta.apply(lambda m: m["op_label"])
            sub_cat["IP_Direct_Fraction"] = _pmeta.apply(lambda m: m["ip_frac"])
            sub_cat["OP_Direct_Fraction"] = _pmeta.apply(lambda m: m["op_frac"])
            sub_cat["Direct_Amount"] = sub_cat["Amount"] * sub_cat["IP_Direct_Fraction"]
            sub_cat["Indirect_Amount"] = sub_cat["Amount"] - sub_cat["Direct_Amount"]
            sub_cat["Amount_IP_Direct"] = sub_cat["Direct_Amount"]
            sub_cat["Amount_IP_Indirect"] = sub_cat["Indirect_Amount"]
            sub_cat["Amount_OP_Direct"] = sub_cat["Amount"] * sub_cat["OP_Direct_Fraction"]
            sub_cat["Amount_OP_Indirect"] = sub_cat["Amount"] - sub_cat["Amount_OP_Direct"]
            sub_cat["Impact_Type"] = sub_cat["IP_Impact_On_Patient"]
            sub_cat["IP_Direct_Impact_Pct"] = _pmeta.apply(lambda m: m["ip_direct_impact_pct"])
            sub_cat["OP_Direct_Impact_Pct"] = _pmeta.apply(lambda m: m["op_direct_impact_pct"])

            impact_unit = sub_cat.groupby("Unit").agg(
                Total_Spend=("Amount", "sum"),
                Direct_Spend=("Direct_Amount", "sum"),
                Indirect_Spend=("Indirect_Amount", "sum"),
                OP_Direct_Spend=("Amount_OP_Direct", "sum"),
                OP_Indirect_Spend=("Amount_OP_Indirect", "sum"),
            ).reset_index()
            impact_unit = impact_unit.merge(pt_agg, on="Unit", how="left").fillna(0)
            impact_unit["Direct_Spend_per_100_IP"] = np.where(
                impact_unit["IP_Admissions"] > 0,
                (impact_unit["Direct_Spend"] / (impact_unit["IP_Admissions"] / 100)).round(0), 0
            )
            impact_unit["Indirect_Spend_per_100_IP"] = np.where(
                impact_unit["IP_Admissions"] > 0,
                (impact_unit["Indirect_Spend"] / (impact_unit["IP_Admissions"] / 100)).round(0), 0
            )
            impact_unit["OP_Direct_per_1000_OP"] = np.where(
                impact_unit["OP_Consultations"] > 0,
                (impact_unit["OP_Direct_Spend"] / (impact_unit["OP_Consultations"] / 1000)).round(2), 0.0
            )
            impact_unit["OP_Indirect_per_1000_OP"] = np.where(
                impact_unit["OP_Consultations"] > 0,
                (impact_unit["OP_Indirect_Spend"] / (impact_unit["OP_Consultations"] / 1000)).round(2), 0.0
            )
            impact_unit["PO_Value_Per_IP"] = np.where(
                impact_unit["IP_Admissions"] > 0,
                (impact_unit["Total_Spend"] / impact_unit["IP_Admissions"]).round(2), 0.0
            )
            impact_unit["PO_Value_Per_OP"] = np.where(
                impact_unit["OP_Consultations"] > 0,
                (impact_unit["Total_Spend"] / impact_unit["OP_Consultations"]).round(2), 0.0
            )
            impact_unit["PO_Value_Per_Total_Patient"] = np.where(
                impact_unit["Total_Patients"] > 0,
                (impact_unit["Total_Spend"] / impact_unit["Total_Patients"]).round(2), 0.0
            )
            impact_unit["Direct (₹)"] = pd.to_numeric(impact_unit["Direct_Spend"], errors="coerce").fillna(0).round(2)
            impact_unit["Indirect (₹)"] = pd.to_numeric(impact_unit["Indirect_Spend"], errors="coerce").fillna(0).round(2)
            impact_unit["OP_Direct (₹)"] = pd.to_numeric(impact_unit["OP_Direct_Spend"], errors="coerce").fillna(0).round(2)
            impact_unit["OP_Indirect (₹)"] = pd.to_numeric(impact_unit["OP_Indirect_Spend"], errors="coerce").fillna(0).round(2)
            out["Direct vs Indirect Impact"] = impact_unit[[
                "Unit", "IP_Admissions", "OP_Consultations", "Total_Patients",
                "Direct (₹)", "Indirect (₹)", "OP_Direct (₹)", "OP_Indirect (₹)",
                "Direct_Spend_per_100_IP", "Indirect_Spend_per_100_IP",
                "OP_Direct_per_1000_OP", "OP_Indirect_per_1000_OP",
                "PO_Value_Per_IP", "PO_Value_Per_OP", "PO_Value_Per_Total_Patient",
            ]].rename(columns={
                "IP_Admissions": "IP", "OP_Consultations": "OP",
                "Direct_Spend_per_100_IP": "IP-Direct Spend/100 IP",
                "Indirect_Spend_per_100_IP": "IP-Indirect Spend/100 IP",
            })

            # Cross verification: Patient volume vs IP-linked direct / indirect spend
            tot_pat = impact_unit["Total_Patients"].sum()
            tot_direct = impact_unit["Direct_Spend"].sum()
            tot_indirect = impact_unit["Indirect_Spend"].sum()
            impact_unit["Expected_Direct"] = np.where(tot_pat > 0,
                (impact_unit["Total_Patients"] / tot_pat) * tot_direct, 0)
            impact_unit["Direct_Variance"] = impact_unit["Direct_Spend"] - impact_unit["Expected_Direct"]
            impact_unit["Direct_Variance_Pct"] = np.where(impact_unit["Expected_Direct"] > 0,
                (impact_unit["Direct_Variance"] / impact_unit["Expected_Direct"] * 100).round(0), 0)
            impact_unit["Direct_Status"] = np.where(
                impact_unit["Direct_Variance_Pct"].abs() <= 20, "OK",
                np.where(impact_unit["Direct_Variance_Pct"] > 20, "High (review)", "Low (review)")
            )
            indirect_per_pat_series = impact_unit["Indirect_Spend"] / impact_unit["Total_Patients"].replace(0, np.nan)
            med_indirect_per_pat = indirect_per_pat_series.median()
            if pd.isna(med_indirect_per_pat) or med_indirect_per_pat <= 0:
                med_indirect_per_pat = 1.0
            impact_unit["Indirect_per_Patient"] = np.where(
                impact_unit["Total_Patients"] > 0,
                (impact_unit["Indirect_Spend"] / impact_unit["Total_Patients"]).round(0), 0
            )
            impact_unit["Indirect_vs_Median"] = np.where(med_indirect_per_pat > 0,
                (impact_unit["Indirect_per_Patient"] / med_indirect_per_pat).round(0), 0)
            impact_unit["Indirect_Status"] = np.where(
                impact_unit["Indirect_vs_Median"].between(0.5, 2.0), "OK",
                np.where(impact_unit["Indirect_vs_Median"] > 2, "High (facility-heavy)", "Low")
            )
            cv_cols = ["Unit", "IP_Admissions", "OP_Consultations", "Total_Patients",
                      "Direct_Spend", "Expected_Direct", "Direct_Variance", "Direct_Variance_Pct", "Direct_Status",
                      "Indirect_Spend", "Indirect_per_Patient", "Indirect_vs_Median", "Indirect_Status"]
            cv_df = impact_unit[cv_cols].copy()
            cv_df["Direct_Spend"] = pd.to_numeric(cv_df["Direct_Spend"], errors="coerce").fillna(0).round(2)
            cv_df["Expected_Direct"] = pd.to_numeric(cv_df["Expected_Direct"], errors="coerce").fillna(0).round(2)
            cv_df["Direct_Variance"] = pd.to_numeric(cv_df["Direct_Variance"], errors="coerce").fillna(0).round(2)
            cv_df["Indirect_Spend"] = pd.to_numeric(cv_df["Indirect_Spend"], errors="coerce").fillna(0).round(2)
            cv_df = cv_df.rename(columns={
                "IP_Admissions": "IP", "OP_Consultations": "OP",
                "Direct_Spend": "IP-Direct (₹)", "Expected_Direct": "Expected IP-Direct (₹)",
                "Direct_Variance": "IP-Direct Variance (₹)", "Indirect_Spend": "IP-Indirect (₹)",
            })
            out["Patient Direct Indirect Verification"] = cv_df

            if not sub_cat.empty:
                spend_cat_unit_detail = sub_cat.groupby(["Category", "Unit"]).agg(
                    Spend=("Amount", "sum"),
                    Direct_Spend=("Direct_Amount", "sum"),
                    Indirect_Spend=("Indirect_Amount", "sum"),
                    OP_Direct_Spend=("Amount_OP_Direct", "sum"),
                    OP_Indirect_Spend=("Amount_OP_Indirect", "sum"),
                    IP_Impact_On_Patient=("IP_Impact_On_Patient", "first"),
                    OP_Impact_On_Patient=("OP_Impact_On_Patient", "first"),
                    IP_Direct_Impact_Pct=("IP_Direct_Impact_Pct", "first"),
                    OP_Direct_Impact_Pct=("OP_Direct_Impact_Pct", "first"),
                ).reset_index()
                spend_cat_unit_detail = spend_cat_unit_detail.merge(pt_agg, on="Unit", how="left").fillna(0)
                spend_cat_unit_detail["Spend_per_100_IP"] = np.where(
                    spend_cat_unit_detail["IP_Admissions"] > 0,
                    (spend_cat_unit_detail["Spend"] / (spend_cat_unit_detail["IP_Admissions"] / 100)).round(0), 0
                )
                spend_cat_unit_detail["Spend_per_1000_OP"] = np.where(
                    spend_cat_unit_detail["OP_Consultations"] > 0,
                    (spend_cat_unit_detail["Spend"] / (spend_cat_unit_detail["OP_Consultations"] / 1000)).round(0), 0
                )
                spend_cat_unit_detail["Spend_per_Patient"] = np.where(
                    spend_cat_unit_detail["Total_Patients"] > 0,
                    (spend_cat_unit_detail["Spend"] / spend_cat_unit_detail["Total_Patients"]).round(2), 0
                )
                spend_cat_unit_detail["Direct_per_100_IP"] = np.where(
                    spend_cat_unit_detail["IP_Admissions"] > 0,
                    (spend_cat_unit_detail["Direct_Spend"] / (spend_cat_unit_detail["IP_Admissions"] / 100)).round(0), 0
                )
                spend_cat_unit_detail["Indirect_per_100_IP"] = np.where(
                    spend_cat_unit_detail["IP_Admissions"] > 0,
                    (spend_cat_unit_detail["Indirect_Spend"] / (spend_cat_unit_detail["IP_Admissions"] / 100)).round(0), 0
                )
                spend_cat_unit_detail["Direct_per_1000_OP"] = np.where(
                    spend_cat_unit_detail["OP_Consultations"] > 0,
                    (spend_cat_unit_detail["Direct_Spend"] / (spend_cat_unit_detail["OP_Consultations"] / 1000)).round(0), 0
                )
                spend_cat_unit_detail["Indirect_per_1000_OP"] = np.where(
                    spend_cat_unit_detail["OP_Consultations"] > 0,
                    (spend_cat_unit_detail["Indirect_Spend"] / (spend_cat_unit_detail["OP_Consultations"] / 1000)).round(0), 0
                )
                spend_cat_unit_detail["OP_Dir_per_1000_OP"] = np.where(
                    spend_cat_unit_detail["OP_Consultations"] > 0,
                    (spend_cat_unit_detail["OP_Direct_Spend"] / (spend_cat_unit_detail["OP_Consultations"] / 1000)).round(2), 0.0
                )
                spend_cat_unit_detail["OP_Ind_per_1000_OP"] = np.where(
                    spend_cat_unit_detail["OP_Consultations"] > 0,
                    (spend_cat_unit_detail["OP_Indirect_Spend"] / (spend_cat_unit_detail["OP_Consultations"] / 1000)).round(2), 0.0
                )
                ps_cols = [
                    "Unit", "Category", "IP_Impact_On_Patient", "OP_Impact_On_Patient",
                    "IP_Direct_Impact_Pct", "OP_Direct_Impact_Pct",
                    "IP_Admissions", "OP_Consultations", "Total_Patients",
                    "Spend", "Direct_Spend", "Indirect_Spend", "OP_Direct_Spend", "OP_Indirect_Spend",
                    "Spend_per_100_IP", "Spend_per_1000_OP", "Spend_per_Patient",
                    "Direct_per_100_IP", "Indirect_per_100_IP", "Direct_per_1000_OP", "Indirect_per_1000_OP",
                    "OP_Dir_per_1000_OP", "OP_Ind_per_1000_OP",
                ]
                ps_df = spend_cat_unit_detail[ps_cols].copy()
                ps_df["Spend (₹)"] = pd.to_numeric(ps_df["Spend"], errors="coerce").fillna(0).round(2)
                ps_df["IP-Direct (₹)"] = pd.to_numeric(ps_df["Direct_Spend"], errors="coerce").fillna(0).round(2)
                ps_df["IP-Indirect (₹)"] = pd.to_numeric(ps_df["Indirect_Spend"], errors="coerce").fillna(0).round(2)
                ps_df["OP-Direct (₹)"] = pd.to_numeric(ps_df["OP_Direct_Spend"], errors="coerce").fillna(0).round(2)
                ps_df["OP-Indirect (₹)"] = pd.to_numeric(ps_df["OP_Indirect_Spend"], errors="coerce").fillna(0).round(2)
                ps_df = ps_df.drop(columns=["Spend", "Direct_Spend", "Indirect_Spend", "OP_Direct_Spend", "OP_Indirect_Spend"])
                ps_df = ps_df.sort_values(["Unit", "Spend (₹)"], ascending=[True, False])
                ps_df = ps_df.rename(columns={
                    "IP_Admissions": "IP", "OP_Consultations": "OP",
                    "IP_Direct_Impact_Pct": "IP direct impact %",
                    "OP_Direct_Impact_Pct": "OP direct impact %",
                    "Spend_per_100_IP": "Spend/100 IP", "Spend_per_1000_OP": "Spend/1000 OP",
                    "Spend_per_Patient": "Cost/Total Patient",
                    "Direct_per_100_IP": "IP-Direct/100 IP", "Indirect_per_100_IP": "IP-Indirect/100 IP",
                    "Direct_per_1000_OP": "IP-Direct/1000 OP (legacy)", "Indirect_per_1000_OP": "IP-Indirect/1000 OP (legacy)",
                    "OP_Dir_per_1000_OP": "OP-Direct/1000 OP", "OP_Ind_per_1000_OP": "OP-Indirect/1000 OP",
                })
                out["Patient Spend by Category"] = ps_df
            else:
                out["Patient Spend by Category"] = pd.DataFrame({"Note": ["No category data for patient spend analysis."]})
        else:
            out["Deep Impact Note"] = pd.DataFrame({
                "Note": ["Map Category column for category-wise and item-level impact analysis."]
            })

        out["_chart_data"] = {
            "unit_merge": unit_merge,
            "spend_cat_unit": spend_cat_unit if has_cat else None,
            "bench_unit": bench_unit,
            "pt_summary": pt_summary,
            "patient_verification": out.get("Patient Verification"),
            "why_consumes_more": out.get("Why Unit Consumes More"),
            "item_drivers": out.get("Item Impact Drivers"),
            "direct_indirect": out.get("Direct vs Indirect Impact"),
            "patient_direct_indirect_verif": out.get("Patient Direct Indirect Verification"),
            "patient_spend_by_cat": out.get("Patient Spend by Category"),
        }
    except Exception as e:
        out["Deep Impact Note"] = pd.DataFrame({"Note": [f"Error: {str(e)[:150]}"]})
        out["_chart_data"] = None

    return out


def build_category_unit_detailed_report(po_dedup: pd.DataFrame, col_map: dict,
                                        patient_df: pd.DataFrame = None, patient_col_map: dict = None) -> dict:
    """
    Build sheets for a separate Excel: Category × Unit data, why orders high by unit,
    Top 10 items per category, Top 10 per category-unit, Furniture World items,
    Patient footfall by unit, Patient exp analysis (₹375/patient).
    """
    out = {}
    has_cat = col_map.get("category") and "Category" in po_dedup.columns and (po_dedup["Category"] != "").any()
    has_unit = col_map.get("unit") and "Unit" in po_dedup.columns and (po_dedup["Unit"] != "").any()

    sub = po_dedup[(po_dedup["Category"] != "") & (po_dedup["Unit"] != "")] if has_cat and has_unit else pd.DataFrame()

    # ---- Patient Footfall by Unit & Patient Exp 375 Analysis ----
    if patient_df is not None and patient_col_map and has_unit:
        try:
            pt = patient_df.copy()
            m_series = pt[patient_col_map["month"]]
            pt["YearMonth"] = pd.to_datetime(m_series, errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
            pt["Unit"] = pt[patient_col_map["unit"]].astype(str).str.strip()
            if patient_col_map.get("unit_mapping"):
                mapping = {}
                for part in str(patient_col_map["unit_mapping"]).split(","):
                    part = part.strip()
                    if "=" in part:
                        loc, code = part.split("=", 1)
                        mapping[loc.strip()] = code.strip()
                        mapping[loc.strip().upper()] = code.strip()
                pt["Unit"] = pt["Unit"].replace(mapping)
            ip_col = patient_col_map.get("ip")
            op_col = patient_col_map.get("op")
            pt["IP"] = pd.to_numeric(pt[ip_col], errors="coerce").fillna(0) if ip_col else 0
            pt["OP"] = pd.to_numeric(pt[op_col], errors="coerce").fillna(0) if op_col else 0
            pt["Total_Patients"] = pt["IP"] + pt["OP"]

            # 1. Patient Footfall by Unit (IP vs OP comparison)
            pt_agg = pt.groupby("Unit").agg(IP_Admissions=("IP", "sum"), OP_Consultations=("OP", "sum"), Total_Patients=("Total_Patients", "sum")).reset_index()
            pt_agg = pt_agg[pt_agg["Unit"] != ""]
            if not pt_agg.empty:
                tot_ip, tot_op = pt_agg["IP_Admissions"].sum(), pt_agg["OP_Consultations"].sum()
                pt_agg["% of Total IP"] = np.where(tot_ip > 0, (pt_agg["IP_Admissions"] / tot_ip * 100).round(0), 0)
                pt_agg["% of Total OP"] = np.where(tot_op > 0, (pt_agg["OP_Consultations"] / tot_op * 100).round(0), 0)
                pt_agg = pt_agg.sort_values("Total_Patients", ascending=False)
                out["Patient Footfall by Unit"] = pt_agg[["Unit", "IP_Admissions", "OP_Consultations", "Total_Patients", "% of Total IP", "% of Total OP"]]

            # 2. Patient Exp Analysis (₹375/patient): Expected vs Actual, Category More/Less
            if not pt_agg.empty:
                spend_unit = po_dedup[po_dedup["Unit"] != ""].groupby("Unit")["Amount"].sum().reset_index()
                spend_unit.columns = ["Unit", "Actual_Spend"]
                pt_spend = pt_agg.merge(spend_unit, on="Unit", how="left").fillna(0)
                pt_spend["Expected_Exp"] = (pt_spend["Total_Patients"] * PATIENT_EXP_PER_HEAD).round(0)
                pt_spend["Variance"] = (pt_spend["Actual_Spend"] - pt_spend["Expected_Exp"]).round(2)
                pt_spend["Actual (₹)"] = pd.to_numeric(pt_spend["Actual_Spend"], errors="coerce").fillna(0).round(2)
                pt_spend["Expected (₹)"] = pd.to_numeric(pt_spend["Expected_Exp"], errors="coerce").fillna(0).round(2)

                exp_summary = pt_spend[["Unit", "Total_Patients", "Expected (₹)", "Actual (₹)", "Variance"]].copy()
                exp_summary["Category"] = ""
                exp_summary["Amount (₹)"] = ""
                exp_summary["% of Unit"] = ""
                exp_summary["Level"] = ""
                parts = [
                    pd.DataFrame([{"Unit": "Unit Summary (Expected = ₹375 × Total Patients)", "Total_Patients": "", "Expected (₹)": "", "Actual (₹)": "", "Variance": "", "Category": "", "Amount (₹)": "", "% of Unit": "", "Level": ""}]),
                    exp_summary,
                ]
                if has_cat:
                    cat_unit_spend = po_dedup[(po_dedup["Category"] != "") & (po_dedup["Unit"] != "")].groupby(["Unit", "Category"])["Amount"].sum().reset_index()
                    if not cat_unit_spend.empty:
                        unit_totals = cat_unit_spend.groupby("Unit")["Amount"].sum().reset_index()
                        unit_totals.columns = ["Unit", "Unit_Total"]
                        cat_unit_spend = cat_unit_spend.merge(unit_totals, on="Unit")
                        cat_unit_spend["% of Unit"] = np.where(cat_unit_spend["Unit_Total"] > 0,
                            (cat_unit_spend["Amount"] / cat_unit_spend["Unit_Total"] * 100).round(2), 0)
                        median_spend = cat_unit_spend.groupby("Unit")["Amount"].transform("median")
                        cat_unit_spend["Level"] = np.where(cat_unit_spend["Amount"] >= median_spend, "More", "Less")
                        cat_unit_spend["Amount (₹)"] = pd.to_numeric(cat_unit_spend["Amount"], errors="coerce").fillna(0).round(2)
                        cat_breakdown = cat_unit_spend[["Unit", "Category", "Amount (₹)", "% of Unit", "Level"]].copy()
                        cat_breakdown["Total_Patients"] = ""
                        cat_breakdown["Expected (₹)"] = ""
                        cat_breakdown["Actual (₹)"] = ""
                        cat_breakdown["Variance"] = ""
                        parts.extend([
                            pd.DataFrame([{"Unit": "Category by Unit (More = above median, Less = below)", "Total_Patients": "", "Expected (₹)": "", "Actual (₹)": "", "Variance": "", "Category": "", "Amount (₹)": "", "% of Unit": "", "Level": ""}]),
                            cat_breakdown,
                        ])
                cols = ["Unit", "Total_Patients", "Expected (₹)", "Actual (₹)", "Variance", "Category", "Amount (₹)", "% of Unit", "Level"]
                out["Patient Exp 375 Analysis"] = pd.concat(parts, ignore_index=True)[cols].fillna("")
            else:
                out["Patient Exp 375 Analysis"] = pd.DataFrame({"Note": ["No patient data after mapping. Check Unit mapping."]})
        except Exception as e:
            out["Patient Footfall by Unit"] = pd.DataFrame({"Note": [f"Could not process patient data: {str(e)[:100]}"]})
            out["Patient Exp 375 Analysis"] = pd.DataFrame({"Note": ["Upload and map patient data for Patient Exp analysis (₹375/patient)."]})
    else:
        out["Patient Footfall by Unit"] = pd.DataFrame({"Note": ["Upload patient data and map Unit for IP/OP footfall comparison."]})
        out["Patient Exp 375 Analysis"] = pd.DataFrame({"Note": ["Upload patient data and map Unit for Patient Exp analysis (Expected = ₹375 × Total Patients)."]})

    # 1. Category-wise Unit-wise (values in ₹, 2 dp)
    if has_cat and has_unit and not sub.empty:
        pivot_cu = pd.pivot_table(sub, values="Amount", index="Category", columns="Unit", aggfunc="sum", fill_value=0)
        pivot_cu["_Total"] = pivot_cu.sum(axis=1)
        pivot_cu = pivot_cu.sort_values("_Total", ascending=False).drop(columns=["_Total"])
        pivot_r = pivot_cu.round(2).reset_index()
        pivot_r.insert(0, "S.No", range(1, len(pivot_r) + 1))
        out["Category Unit Wise"] = pivot_r
    else:
        out["Category Unit Wise"] = pd.DataFrame({"Note": ["Map Category and Unit columns for category-wise unit-wise data (₹)."]})

    # 2. Why orders high in some units for each category
    if has_cat and has_unit and not sub.empty:
        cat_unit_agg = sub.groupby(["Category", "Unit"]).agg(
            PO_Count=("PO_Number", "nunique"),
            Total_Spend=("Amount", "sum"),
            GRN_Value=("GRN_Value", "sum"),
        ).reset_index()
        cat_unit_agg["Avg_PO_Value"] = (cat_unit_agg["Total_Spend"] / cat_unit_agg["PO_Count"]).replace([np.inf, -np.inf], 0).fillna(0)
        cat_totals = cat_unit_agg.groupby("Category").agg(Cat_Total=("Total_Spend", "sum")).reset_index()
        cat_unit_agg = cat_unit_agg.merge(cat_totals, on="Category")
        cat_unit_agg["Pct_of_Category"] = np.where(cat_unit_agg["Cat_Total"] > 0,
            (cat_unit_agg["Total_Spend"] / cat_unit_agg["Cat_Total"] * 100).round(0), 0)

        rows = []
        for cat in cat_unit_agg["Category"].unique():
            cdf = cat_unit_agg[cat_unit_agg["Category"] == cat].sort_values("Total_Spend", ascending=False)
            cdf = cdf.reset_index(drop=True)
            top_unit = cdf.iloc[0]
            reason = []
            if top_unit["PO_Count"] == cdf["PO_Count"].max() and len(cdf) > 1:
                reason.append("Highest PO count")
            if top_unit["Avg_PO_Value"] >= cdf["Avg_PO_Value"].quantile(0.75):
                reason.append("Higher avg order value")
            if top_unit["Pct_of_Category"] >= 40:
                reason.append(f"~{int(top_unit['Pct_of_Category'])}% of category spend")
            insight = "; ".join(reason) if reason else "Top spender in this category"
            for i, r in cdf.iterrows():
                rows.append({
                    "Category": r["Category"],
                    "Unit": r["Unit"],
                    "PO Count": int(r["PO_Count"]),
                    "Total Spend (₹)": round(float(r["Total_Spend"]), 2),
                    "Avg PO Value (₹)": round(float(r["Avg_PO_Value"]), 2),
                    "% of Category": r["Pct_of_Category"],
                    "Rank in Category": i + 1,
                    "Why High": insight if i == 0 else "",
                })
        df_why = pd.DataFrame(rows)
        out["Why Orders High By Unit"] = df_why
    else:
        out["Why Orders High By Unit"] = pd.DataFrame({"Note": ["Map Category and Unit to see why orders are high in some units per category."]})

    # 3. Top 10 items per category (justify category-wise spend), with Unit when available
    if has_cat:
        cat_sub = po_dedup[po_dedup["Category"] != ""]
        if has_unit:
            cat_sub = cat_sub[cat_sub["Unit"] != ""]
        if not cat_sub.empty:
            grp = ["Category", "Item"] + (["Unit"] if has_unit else [])
            item_cat = cat_sub.groupby(grp).agg(
                Amount=("Amount", "sum"),
                PO_Count=("PO_Number", "nunique"),
                GRN_Value=("GRN_Value", "sum"),
                Vendor=("Vendor", "first"),
            ).reset_index()
            def _top10_rank(g):
                t = g.nlargest(10, "Amount")
                return t.assign(Rank=range(1, len(t) + 1))
            top10_per_cat = item_cat.groupby("Category", group_keys=False).apply(_top10_rank).reset_index(drop=True)
            top10_per_cat["Amount (₹)"] = pd.to_numeric(top10_per_cat["Amount"], errors="coerce").fillna(0).round(2)
            top10_per_cat["GRN Value (₹)"] = pd.to_numeric(top10_per_cat["GRN_Value"], errors="coerce").fillna(0).round(2)
            cols = ["Category"] + (["Unit"] if has_unit else []) + ["Rank", "Item", "Amount (₹)", "PO_Count", "GRN Value (₹)", "Vendor"]
            top10_per_cat = top10_per_cat[[c for c in cols if c in top10_per_cat.columns]]
            top10_per_cat = top10_per_cat.rename(columns={"PO_Count": "PO Count"})
            out["Top 10 Items Per Category"] = top10_per_cat
        else:
            out["Top 10 Items Per Category"] = pd.DataFrame({"Note": ["No category data. Map Category column and ensure values exist."]})
    else:
        out["Top 10 Items Per Category"] = pd.DataFrame({"Note": ["Map Category column for top 10 items per category."]})

    # 4. Top 10 items per category per unit (justify unit-wise + category-wise)
    if has_cat and has_unit and not sub.empty:
        item_cu = sub.groupby(["Category", "Unit", "Item"]).agg(
            Amount=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
        ).reset_index()
        def _top10_cu_rank(g):
            t = g.nlargest(10, "Amount")
            return t.assign(Rank=range(1, len(t) + 1))
        top10_cu = item_cu.groupby(["Category", "Unit"], group_keys=False).apply(_top10_cu_rank).reset_index(drop=True)
        top10_cu["Amount (₹)"] = pd.to_numeric(top10_cu["Amount"], errors="coerce").fillna(0).round(2)
        top10_cu = top10_cu[["Category", "Unit", "Rank", "Item", "Amount (₹)", "PO_Count"]]
        top10_cu = top10_cu.rename(columns={"PO_Count": "PO Count"})
        out["Top 10 Items Cat Unit"] = top10_cu
    else:
        out["Top 10 Items Cat Unit"] = pd.DataFrame({"Note": ["Map Category and Unit for top 10 items per category per unit."]})

    # 5a. Category-wise sheets: unit-wise orders month-wise with PO count, value, and difference for analysis
    if has_cat and has_unit and not sub.empty:
        def _fmt_month(ym):
            try:
                y, m = str(ym).split("-")
                mon = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][int(m)-1]
                return f"{mon}'{y[2:]}"
            except Exception:
                return str(ym)

        units_list = sorted(sub["Unit"].dropna().unique())
        units_list = [u for u in units_list if u]
        for cat in sub["Category"].dropna().unique():
            cat_sub = sub[sub["Category"] == cat]
            if cat_sub.empty:
                continue
            # Aggregate by Item, YearMonth, Unit
            agg_cat = cat_sub.groupby(["Item", "YearMonth", "Unit"]).agg(
                Qty=("Quantity", "sum"),
                PO_Value=("Amount", "sum"),
                PO_Count=("PO_Number", "nunique"),
            ).reset_index()
            # Pivot: Unit columns (HTC, SMJ, SEC, MLK) with Qty as values
            pivot_qty = agg_cat.pivot_table(
                index=["Item", "YearMonth"], columns="Unit", values="Qty",
                aggfunc="sum", fill_value=0
            ).reset_index()
            # Also get total PO count and PO value per Item-Month (from first aggregation, sum across units)
            tot_agg = cat_sub.groupby(["Item", "YearMonth"]).agg(
                Qty=("Quantity", "sum"),
                PO_Value=("Amount", "sum"),
                PO_Count=("PO_Number", "nunique"),
            ).reset_index()
            # Merge pivot with totals (Qty, PO_Value, PO_Count from tot_agg)
            cat_detail = pivot_qty.merge(
                tot_agg[["Item", "YearMonth", "Qty", "PO_Value", "PO_Count"]],
                on=["Item", "YearMonth"],
                how="left"
            )
            # Compute difference between units (max - min of unit qty columns)
            unit_cols = [c for c in pivot_qty.columns if c not in ("Item", "YearMonth")]
            if unit_cols:
                cat_detail["Difference_Between_Units"] = (
                    cat_detail[unit_cols].max(axis=1) - cat_detail[unit_cols].min(axis=1)
                ).round(0)
            else:
                cat_detail["Difference_Between_Units"] = 0
            # Reorder columns: Category, Product Name, Month, Qty, PO Value, HTC, SMJ, SEC, MLK, PO Count, Difference
            cat_detail["Category"] = cat
            cat_detail["Month"] = cat_detail["YearMonth"].apply(_fmt_month)
            base_cols = ["Category", "Item", "Month", "Qty", "PO_Value"]
            unit_cols_ordered = [u for u in units_list if u in cat_detail.columns]
            out_cols = base_cols + unit_cols_ordered + ["PO_Count", "Difference_Between_Units"]
            cat_detail = cat_detail[[c for c in out_cols if c in cat_detail.columns]]
            cat_detail = cat_detail.rename(columns={
                "Item": "Product Name",
                "PO_Value": "PO Value",
                "PO_Count": "PO Count",
            })
            for c in ["PO Value", "Qty", "Difference_Between_Units"] + unit_cols_ordered:
                if c in cat_detail.columns:
                    cat_detail[c] = pd.to_numeric(cat_detail[c], errors="coerce").fillna(0).round(2)
            # Sort by Month, then Product
            cat_detail = cat_detail.sort_values(["Month", "Product Name"])
            cat_detail.insert(0, "S.No", range(1, len(cat_detail) + 1))
            safe_sheet = re.sub(r'[\\/*?:\[\]]', '', str(cat)[:31])
            # Ensure unique sheet name (Excel limit 31 chars, case-insensitive - Excel treats "Linen" == "linen")
            _used = {k.lower() for k in out}
            sheet_key = safe_sheet
            idx = 1
            while sheet_key.lower() in _used:
                sheet_key = (safe_sheet[:28] + f"_{idx}")[:31]
                idx += 1
            _used.add(sheet_key.lower())
            out[sheet_key] = cat_detail

    # 5. Furniture World vendor items (case-insensitive)
    fw_mask = po_dedup["Vendor"].astype(str).str.lower().str.contains("furniture world", na=False, regex=False)
    fw_sub = po_dedup[fw_mask]
    if not fw_sub.empty:
        grp_cols = ["Item"]
        if has_unit and (fw_sub["Unit"] != "").any():
            grp_cols.append("Unit")
        if has_cat and (fw_sub["Category"] != "").any():
            grp_cols.append("Category")
        fw_agg = fw_sub.groupby(grp_cols).agg(
            Amount=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
            GRN_Value=("GRN_Value", "sum"),
            Quantity=("Quantity", "sum"),
        ).reset_index()
        fw_agg["Amount (₹)"] = pd.to_numeric(fw_agg["Amount"], errors="coerce").fillna(0).round(2)
        fw_agg["GRN Value (₹)"] = pd.to_numeric(fw_agg["GRN_Value"], errors="coerce").fillna(0).round(2)
        fw_agg = fw_agg.sort_values("Amount", ascending=False)
        out["Furniture World Items"] = fw_agg
    else:
        out["Furniture World Items"] = pd.DataFrame({
            "Note": ["No items found for vendor containing 'Furniture World'. Check Vendor column mapping."]
        })

    return out


def build_custom_analysis_excel(po_dedup: pd.DataFrame, col_map: dict,
                                analysis_by: str,
                                filter_items: list = None, filter_units: list = None,
                                filter_months: list = None, filter_po_types: list = None,
                                exclude_category: str = None,
                                filter_po_amount_min: float = None, filter_po_amount_max: float = None) -> bytes:
    """
    Build custom analysis Excel based on user-selected dimension and filters.
    analysis_by: "Items" | "Unit" | "Month" | "PO Type" | "PO Number" | "PO Amount" | "Category"
    """
    df = po_dedup.copy()
    if df.empty:
        return None

    # Apply filters
    if filter_items and len(filter_items) > 0 and "Item" in df.columns:
        df = df[df["Item"].isin(filter_items)]
    if filter_units and len(filter_units) > 0 and "Unit" in df.columns and (df["Unit"] != "").any():
        df = df[df["Unit"].isin(filter_units)]
    if filter_months and len(filter_months) > 0 and "YearMonth" in df.columns:
        df = df[df["YearMonth"].isin(filter_months)]
    if filter_po_types and len(filter_po_types) > 0 and "Order_Type" in df.columns and (df["Order_Type"] != "").any():
        df = df[df["Order_Type"].isin(filter_po_types)]
    if exclude_category and "Category" in df.columns:
        df = df[df["Category"] != exclude_category]
    if filter_po_amount_min is not None and filter_po_amount_min > 0 and "Amount" in df.columns:
        df = df[df["Amount"] >= filter_po_amount_min]
    if filter_po_amount_max is not None and filter_po_amount_max > 0 and "Amount" in df.columns:
        df = df[df["Amount"] <= filter_po_amount_max]

    if df.empty:
        return None

    def _fmt_month(ym):
        try:
            y, m = str(ym).split("-")
            mon = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][int(m)-1]
            return f"{mon}'{y[2:]}"
        except Exception:
            return str(ym)

    sheets = {}

    if analysis_by == "Items":
        # Summary sheet: Item | HTC | SMJ | MLK | SEC | Qty | PO Value | GRN Value (unit-wise pivot + totals)
        unit_order = ["HTC", "SMJ", "MLK", "SEC"]
        grp_totals = df.groupby("Item").agg(
            Quantity=("Quantity", "sum"),
            PO_Value=("Amount", "sum"),
            GRN_Value=("GRN_Value", "sum"),
        ).reset_index()
        if "Unit" in df.columns and (df["Unit"] != "").any():
            unit_sub = df[df["Unit"] != ""]
            pivot_po = unit_sub.pivot_table(values="Amount", index="Item", columns="Unit", aggfunc="sum", fill_value=0)
            pivot_grn = unit_sub.pivot_table(values="GRN_Value", index="Item", columns="Unit", aggfunc="sum", fill_value=0)
            # Prefer PO Value for unit columns; use same structure as pivot_po
            unit_cols = [u for u in unit_order if u in pivot_po.columns] + [u for u in pivot_po.columns if u not in unit_order]
            if unit_cols:
                items_summary = pivot_po[unit_cols].copy()
                items_summary.columns = [f"{u}" for u in unit_cols]
                items_summary = items_summary.reset_index()
                items_summary = items_summary.merge(
                    grp_totals[["Item", "Quantity", "PO_Value", "GRN_Value"]],
                    on="Item", how="left"
                )
                items_summary = items_summary.fillna(0)
                items_summary = items_summary.rename(columns={"Quantity": "Qty", "PO_Value": "PO Value", "GRN_Value": "GRN Value"})
                final_cols = ["Item"] + unit_cols + ["Qty", "PO Value", "GRN Value"]
                items_summary = items_summary[[c for c in final_cols if c in items_summary.columns]]
                items_summary = items_summary.sort_values("PO Value", ascending=False)
                sheets["By Items Summary"] = items_summary
            else:
                grp_totals = grp_totals.rename(columns={"Quantity": "Qty", "PO_Value": "PO Value", "GRN_Value": "GRN Value"})
                grp_totals = grp_totals.sort_values("PO Value", ascending=False)
                sheets["By Items Summary"] = grp_totals[["Item", "Qty", "PO Value", "GRN Value"]]
        else:
            grp_totals = grp_totals.rename(columns={"Quantity": "Qty", "PO_Value": "PO Value", "GRN_Value": "GRN Value"})
            grp_totals = grp_totals.sort_values("PO Value", ascending=False)
            sheets["By Items Summary"] = grp_totals[["Item", "Qty", "PO Value", "GRN Value"]]

    elif analysis_by == "Unit" and "Unit" in df.columns and (df["Unit"] != "").any():
        grp = df[df["Unit"] != ""].groupby("Unit").agg(
            Quantity=("Quantity", "sum"),
            PO_Value=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
            GRN_Value=("GRN_Value", "sum"),
        ).reset_index()
        grp = grp.sort_values("PO_Value", ascending=False)
        grp.columns = ["Unit", "Total Qty", "PO Value", "PO Count", "GRN Value"]
        sheets["By Unit"] = grp

    elif analysis_by == "Month" and "YearMonth" in df.columns:
        grp = df.groupby("YearMonth").agg(
            Quantity=("Quantity", "sum"),
            PO_Value=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
            GRN_Value=("GRN_Value", "sum"),
        ).reset_index().sort_values("YearMonth")
        grp["Month"] = grp["YearMonth"].apply(_fmt_month)
        grp = grp[["YearMonth", "Month", "Quantity", "PO_Value", "PO_Count", "GRN_Value"]]
        grp.columns = ["YearMonth", "Month", "Total Qty", "PO Value", "PO Count", "GRN Value"]
        sheets["By Month"] = grp

    elif analysis_by == "PO Type" and "Order_Type" in df.columns and (df["Order_Type"] != "").any():
        grp = df[df["Order_Type"] != ""].groupby("Order_Type").agg(
            Quantity=("Quantity", "sum"),
            PO_Value=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
            GRN_Value=("GRN_Value", "sum"),
        ).reset_index().sort_values("PO_Value", ascending=False)
        grp.columns = ["PO Type", "Total Qty", "PO Value", "PO Count", "GRN Value"]
        sheets["By PO Type"] = grp

    elif analysis_by == "Category" and "Category" in df.columns and (df["Category"] != "").any():
        grp = df[df["Category"] != ""].groupby("Category").agg(
            Quantity=("Quantity", "sum"),
            PO_Value=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
            GRN_Value=("GRN_Value", "sum"),
        ).reset_index().sort_values("PO_Value", ascending=False)
        grp.columns = ["Category", "Total Qty", "PO Value", "PO Count", "GRN Value"]
        sheets["By Category"] = grp

    elif analysis_by == "PO Number":
        out_cols = ["PO_Number", "Date", "Item", "Quantity", "Amount", "GRN_Value", "YearMonth"]
        if "GRN_Number" in df.columns and (df["GRN_Number"] != "").any():
            out_cols.insert(out_cols.index("PO_Number") + 1, "GRN_Number")
        if "Unit" in df.columns:
            out_cols.insert(out_cols.index("Item") + 1, "Unit")
        if "Order_Type" in df.columns:
            out_cols.insert(out_cols.index("Item") + 1, "Order_Type")
        if "Category" in df.columns:
            out_cols.insert(out_cols.index("Item") + 1, "Category")
        out_cols = [c for c in out_cols if c in df.columns]
        detail = df[out_cols].copy()
        detail["Month"] = detail["YearMonth"].apply(_fmt_month) if "YearMonth" in detail.columns else ""
        detail = detail.sort_values(["YearMonth", "PO_Number"])
        detail.columns = [c.replace("_", " ") if "_" in c else c for c in detail.columns]
        sheets["By PO Number"] = detail

    elif analysis_by == "PO Amount":
        LAKH = 1e5
        def _bucket(a):
            if a < 50000: return "< 50K"
            if a < 1e5: return "50K - 1L"
            if a < 5e5: return "1L - 5L"
            return "> 5L"
        df["Amount_Bucket"] = df["Amount"].apply(_bucket)
        grp = df.groupby("Amount_Bucket").agg(
            Quantity=("Quantity", "sum"),
            PO_Value=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
        ).reset_index()
        order = ["< 50K", "50K - 1L", "1L - 5L", "> 5L"]
        grp["Amount_Bucket"] = pd.Categorical(grp["Amount_Bucket"], categories=order, ordered=True)
        grp = grp.sort_values("Amount_Bucket")
        grp.columns = ["PO Amount Range", "Total Qty", "PO Value", "PO Count"]
        sheets["By PO Amount"] = grp

    else:
        sheets["Custom Analysis"] = pd.DataFrame({"Note": [f"Analysis by '{analysis_by}' - check column mapping."]})

    if not sheets:
        return None

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        for sheet_name, sdf in sheets.items():
            safe_name = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            sdf.to_excel(writer, sheet_name=safe_name, index=False)
            ws = writer.sheets[safe_name]
            for i, col in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[col].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_consumption_store_excel(consumption_raw: pd.DataFrame, col_map: dict) -> bytes:
    """
    Build Excel with store-wise consumption analysis: Item×Store pivot, totals, top items by store, etc.
    col_map: store, item, qty, month (optional), value (optional)
    """
    if consumption_raw is None or consumption_raw.empty or not col_map.get("store") or not col_map.get("item") or not col_map.get("qty"):
        return None
    df = consumption_raw.copy()
    df["Store"] = df[col_map["store"]].astype(str).str.strip()
    df["Item"] = df[col_map["item"]].astype(str).str.strip()
    df["Quantity"] = pd.to_numeric(df[col_map["qty"]], errors="coerce").fillna(0)
    has_month = col_map.get("month") and col_map["month"] in df.columns
    has_value = col_map.get("value") and col_map["value"] in df.columns
    if has_month:
        df["YearMonth"] = pd.to_datetime(df[col_map["month"]], errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
    if has_value:
        df["Value"] = pd.to_numeric(df[col_map["value"]], errors="coerce").fillna(0)
    df = df[(df["Store"] != "") & (df["Item"] != "") & (df["Quantity"] > 0)]
    if df.empty:
        return None

    def _safe_sheet(name, used):
        n = re.sub(r'[\\/*?:\[\]]', '', str(name))[:31]
        base, idx = n, 1
        while n.lower() in used:
            n = (base[:28] + f"_{idx}")[:31]
            idx += 1
        used.add(n.lower())
        return n

    used = set()
    sheets = {}

    # 1. Summary: Total Qty, Total Value (if any), Unique Items, Unique Stores
    tot_qty = df["Quantity"].sum()
    row = {"Total Quantity": tot_qty, "Unique Items": df["Item"].nunique(), "Unique Stores": df["Store"].nunique()}
    if has_value:
        row["Total Value"] = df["Value"].sum()
    sheets[_safe_sheet("Summary", used)] = pd.DataFrame([row])

    # 2. Item × Store pivot (Quantity)
    pivot = df.pivot_table(values="Quantity", index="Item", columns="Store", aggfunc="sum", fill_value=0)
    pivot["Total"] = pivot.sum(axis=1)
    pivot = pivot.sort_values("Total", ascending=False).reset_index()
    pivot.insert(0, "S.No", range(1, len(pivot) + 1))
    sheets[_safe_sheet("Item by Store (Qty)", used)] = pivot

    # 3. Store totals
    store_tot = df.groupby("Store").agg(
        Total_Qty=("Quantity", "sum"),
        Unique_Items=("Item", "nunique"),
    ).reset_index()
    if has_value:
        store_tot["Total_Value"] = df.groupby("Store")["Value"].sum().values
    store_tot = store_tot.sort_values("Total_Qty", ascending=False)
    store_tot.columns = ["Store", "Total Qty", "Unique Items"] + (["Total Value"] if has_value else [])
    sheets[_safe_sheet("Store Totals", used)] = store_tot

    # 4. Item totals
    item_tot = df.groupby("Item").agg(
        Total_Qty=("Quantity", "sum"),
        Unique_Stores=("Store", "nunique"),
    ).reset_index()
    if has_value:
        item_tot["Total_Value"] = df.groupby("Item")["Value"].sum().values
    item_tot = item_tot.sort_values("Total_Qty", ascending=False)
    item_tot.columns = ["Item", "Total Qty", "Unique Stores"] + (["Total Value"] if has_value else [])
    item_tot.insert(0, "Rank", range(1, len(item_tot) + 1))
    sheets[_safe_sheet("Item Totals", used)] = item_tot

    # 5. Top 10 items per store
    top10 = df.groupby(["Store", "Item"]).agg(Quantity=("Quantity", "sum")).reset_index()
    top10 = top10.sort_values(["Store", "Quantity"], ascending=[True, False])
    def _top_n(g, n=10):
        return g.head(n)
    top10 = top10.groupby("Store", group_keys=False).apply(_top_n).reset_index(drop=True)
    top10["Rank"] = top10.groupby("Store").cumcount() + 1
    cols = ["Store", "Rank", "Item", "Quantity"]
    top10 = top10[cols]
    sheets[_safe_sheet("Top 10 Items per Store", used)] = top10

    # 6. Month-wise (if available)
    if has_month:
        month_store = df.pivot_table(values="Quantity", index="YearMonth", columns="Store", aggfunc="sum", fill_value=0)
        month_store["Total"] = month_store.sum(axis=1)
        month_store = month_store.sort_index().reset_index()
        sheets[_safe_sheet("Month-wise by Store", used)] = month_store

    # 7. Raw detail (sample or full - limit rows if huge)
    detail = df[["Store", "Item", "Quantity"] + (["Value"] if has_value else []) + (["YearMonth"] if has_month else [])].copy()
    detail = detail.sort_values(["Store", "Item", "Quantity"], ascending=[True, True, False])
    if len(detail) > 10000:
        detail = detail.head(10000)
        sheets[_safe_sheet("Detail (first 10K rows)", used)] = detail
    else:
        sheets[_safe_sheet("Detail", used)] = detail

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        for sheet_name, sdf in sheets.items():
            sdf.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            for i, col in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[col].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_consumption_store_excel(consumption_df: pd.DataFrame, col_map: dict) -> bytes:
    """
    Build Excel report for store-wise consumption: Item x Store pivot, totals, top items by store,
    month-wise (if available), summary.
    col_map: store, item, qty, month (optional), value (optional)
    """
    store_col = col_map.get("store")
    item_col = col_map.get("item")
    qty_col = col_map.get("qty")
    month_col = col_map.get("month")
    value_col = col_map.get("value")
    if not all([store_col, item_col, qty_col]) or consumption_df.empty:
        return None
    df = consumption_df.copy()
    df["Store"] = df[store_col].astype(str).str.strip()
    df["Item"] = df[item_col].astype(str).str.strip()
    df["Quantity"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)
    df = df[(df["Store"] != "") & (df["Store"] != "nan") & (df["Item"] != "") & (df["Item"] != "nan")]
    if value_col:
        df["Value"] = pd.to_numeric(df[value_col], errors="coerce").fillna(0)
    else:
        df["Value"] = 0
    if month_col:
        df["Month"] = df[month_col].astype(str).str.strip()
    else:
        df["Month"] = "All"
    sheets = {}
    # 1. Item x Store pivot (Quantity)
    pivot_qty = df.pivot_table(values="Quantity", index="Item", columns="Store", aggfunc="sum", fill_value=0)
    pivot_qty["Total_Qty"] = pivot_qty.sum(axis=1)
    pivot_qty = pivot_qty.sort_values("Total_Qty", ascending=False)
    pivot_qty = pivot_qty.reset_index()
    pivot_qty.columns = ["Item"] + [str(c) for c in pivot_qty.columns[1:]]
    sheets["Item x Store (Quantity)"] = pivot_qty
    # 2. Item x Store pivot (Value) if available
    if value_col and df["Value"].sum() > 0:
        pivot_val = df.pivot_table(values="Value", index="Item", columns="Store", aggfunc="sum", fill_value=0)
        pivot_val["Total_Value"] = pivot_val.sum(axis=1)
        pivot_val = pivot_val.sort_values("Total_Value", ascending=False)
        pivot_val = pivot_val.reset_index()
        sheets["Item x Store (Value)"] = pivot_val
    # 3. Store totals
    store_totals = df.groupby("Store").agg(
        Total_Qty=("Quantity", "sum"),
        Total_Value=("Value", "sum"),
        Unique_Items=("Item", "nunique"),
    ).reset_index()
    store_totals = store_totals.sort_values("Total_Qty", ascending=False)
    sheets["Store Totals"] = store_totals
    # 4. Top 15 items overall
    top_items = df.groupby("Item").agg(Qty=("Quantity", "sum"), Value=("Value", "sum")).reset_index()
    top_items = top_items.sort_values("Qty", ascending=False).head(15)
    sheets["Top 15 Items by Quantity"] = top_items
    # 5. Top 10 items per store
    top_per_store = df.groupby(["Store", "Item"]).agg(Qty=("Quantity", "sum")).reset_index()
    top_per_store = top_per_store.sort_values(["Store", "Qty"], ascending=[True, False])
    top_per_store = top_per_store.groupby("Store").head(10).reset_index(drop=True)
    sheets["Top 10 Items per Store"] = top_per_store
    # 6. Month-wise (if available)
    if month_col and df["Month"].nunique() > 1 and "All" not in df["Month"].unique():
        month_store = df.pivot_table(values="Quantity", index="Month", columns="Store", aggfunc="sum", fill_value=0)
        month_store = month_store.reset_index()
        sheets["Month x Store"] = month_store
    # 7. Summary
    summary = pd.DataFrame({
        "Metric": ["Total Records", "Unique Stores", "Unique Items", "Total Quantity", "Total Value (if mapped)"],
        "Value": [
            len(df),
            df["Store"].nunique(),
            df["Item"].nunique(),
            int(df["Quantity"].sum()),
            f"{df['Value'].sum():,.0f}" if value_col else "N/A",
        ],
    })
    sheets["Summary"] = summary
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        used_sheet_names = set()
        for sheet_name, sdf in sheets.items():
            safe_name = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            base_name = safe_name
            idx = 1
            while safe_name.lower() in used_sheet_names:
                safe_name = (base_name[:28] + f"_{idx}")[:31]
                idx += 1
            used_sheet_names.add(safe_name.lower())
            sdf.to_excel(writer, sheet_name=safe_name, index=False)
            ws = writer.sheets[safe_name]
            for i, col in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[col].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_consumption_store_excel(consumption_raw: pd.DataFrame, col_map: dict) -> bytes:
    """
    Build Excel report from consumption details (store-wise item consumption).
    Sheets: Summary, Item×Store pivot, Store totals, Item totals, Top items by store, Month-wise (if month mapped).
    """
    if consumption_raw is None or consumption_raw.empty or not col_map:
        return None
    store_col = col_map.get("store")
    item_col = col_map.get("item")
    qty_col = col_map.get("qty")
    month_col = col_map.get("month")
    value_col = col_map.get("value")
    if not (store_col and item_col and qty_col):
        return None
    df = consumption_raw.copy()
    df["Store"] = df[store_col].astype(str).str.strip()
    df["Item"] = df[item_col].astype(str).str.strip()
    df["Quantity"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)
    df = df[(df["Store"] != "") & (df["Item"] != "") & (df["Quantity"] != "")]
    if value_col:
        df["Value"] = pd.to_numeric(df[value_col], errors="coerce").fillna(0)
    else:
        df["Value"] = 0
    if month_col:
        df["Month"] = df[month_col].astype(str).str.strip()
    else:
        df["Month"] = "All"
    if df.empty:
        return None
    sheets = {}
    # 1. Summary
    tot_qty = df["Quantity"].sum()
    tot_val = df["Value"].sum()
    n_stores = df["Store"].nunique()
    n_items = df["Item"].nunique()
    sheets["Summary"] = pd.DataFrame([
        {"Metric": "Total Quantity Consumed", "Value": f"{tot_qty:,.0f}"},
        {"Metric": "Total Value (if mapped)", "Value": f"{tot_val:,.0f}"},
        {"Metric": "Stores", "Value": n_stores},
        {"Metric": "Unique Items", "Value": n_items},
    ])
    # 2. Item × Store pivot (quantity)
    pivot_qty = pd.pivot_table(df, values="Quantity", index="Item", columns="Store", aggfunc="sum", fill_value=0)
    pivot_qty["Total"] = pivot_qty.sum(axis=1)
    pivot_qty = pivot_qty.sort_values("Total", ascending=False)
    pivot_qty = pivot_qty.reset_index()
    pivot_qty.columns = [str(c) for c in pivot_qty.columns]
    sheets["Item by Store (Qty)"] = pivot_qty
    # 3. Store totals
    store_totals = df.groupby("Store").agg(Quantity=("Quantity", "sum"), Value=("Value", "sum")).reset_index()
    store_totals = store_totals.sort_values("Quantity", ascending=False)
    store_totals["% of Total Qty"] = (store_totals["Quantity"] / tot_qty * 100).round(0)
    sheets["Store Totals"] = store_totals
    # 4. Item totals
    item_totals = df.groupby("Item").agg(Quantity=("Quantity", "sum"), Value=("Value", "sum")).reset_index()
    item_totals = item_totals.sort_values("Quantity", ascending=False)
    item_totals["% of Total Qty"] = (item_totals["Quantity"] / tot_qty * 100).round(0)
    item_totals.columns = ["Item", "Total Quantity", "Total Value", "% of Total Qty"]
    sheets["Item Totals"] = item_totals
    # 5. Top 10 items per store
    top_per_store = df.groupby(["Store", "Item"]).agg(Quantity=("Quantity", "sum")).reset_index()
    def _top10(g):
        return g.nlargest(10, "Quantity").assign(Rank=range(1, min(11, len(g) + 1)))
    top_per_store = top_per_store.groupby("Store", group_keys=False).apply(_top10).reset_index(drop=True)
    sheets["Top 10 Items per Store"] = top_per_store
    # 6. Raw detail (Item, Store, Month, Qty, Value)
    detail = df[["Item", "Store", "Month", "Quantity", "Value"]].copy()
    detail = detail.sort_values(["Store", "Item", "Quantity"], ascending=[True, True, False])
    sheets["Detail"] = detail
    # 7. Month-wise (if month mapped and has values)
    if month_col and df["Month"].nunique() > 1:
        month_pivot = pd.pivot_table(df, values="Quantity", index="Item", columns="Month", aggfunc="sum", fill_value=0)
        month_pivot["Total"] = month_pivot.sum(axis=1)
        month_pivot = month_pivot.sort_values("Total", ascending=False).reset_index()
        sheets["Item by Month"] = month_pivot
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        used = set()
        for sheet_name, sdf in sheets.items():
            safe = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            base, idx = safe, 1
            while safe.lower() in used:
                safe = (base[:28] + f"_{idx}")[:31]
                idx += 1
            used.add(safe.lower())
            sdf.to_excel(writer, sheet_name=safe, index=False)
            ws = writer.sheets[safe]
            for i, col in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[col].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_consumption_store_excel(consumption_df: pd.DataFrame, col_map: dict) -> bytes:
    """Build Excel with store-wise consumption analysis: Item x Store pivot, Store totals, Item totals, Top items, etc."""
    store_col = col_map.get("store")
    item_col = col_map.get("item")
    qty_col = col_map.get("qty")
    month_col = col_map.get("month")
    value_col = col_map.get("value")
    if not all([store_col, item_col, qty_col]):
        return None
    df = consumption_df.copy()
    df["Store"] = df[store_col].astype(str).str.strip()
    df["Item"] = df[item_col].astype(str).str.strip()
    df["Quantity"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)
    df = df[(df["Store"] != "") & (df["Item"] != "")]
    if df.empty:
        return None
    if value_col and value_col in df.columns:
        df["Value"] = pd.to_numeric(df[value_col], errors="coerce").fillna(0)
    else:
        df["Value"] = 0
    if month_col and month_col in df.columns:
        df["Period"] = df[month_col].astype(str)
    else:
        df["Period"] = "All"
    sheets = {}
    # 1. Summary: Total Qty, Total Value, Stores, Items
    summ = pd.DataFrame([{
        "Metric": "Total Quantity Consumed",
        "Value": df["Quantity"].sum()
    }, {"Metric": "Total Value (if mapped)", "Value": df["Value"].sum()},
        {"Metric": "Stores", "Value": df["Store"].nunique()},
        {"Metric": "Unique Items", "Value": df["Item"].nunique()}])
    sheets["Summary"] = summ
    # 2. Item x Store pivot (quantity)
    pivot_qty = df.pivot_table(values="Quantity", index="Item", columns="Store", aggfunc="sum", fill_value=0)
    pivot_qty["Total"] = pivot_qty.sum(axis=1)
    pivot_qty = pivot_qty.sort_values("Total", ascending=False)
    pivot_qty = pivot_qty.reset_index()
    sheets["Item by Store (Qty)"] = pivot_qty
    # 3. Store totals
    store_tot = df.groupby("Store").agg(
        Total_Qty=("Quantity", "sum"),
        Total_Value=("Value", "sum"),
        Unique_Items=("Item", "nunique"),
    ).reset_index().sort_values("Total_Qty", ascending=False)
    store_tot.columns = ["Store", "Total Quantity", "Total Value", "Unique Items"]
    sheets["Store Totals"] = store_tot
    # 4. Item totals (across stores)
    item_tot = df.groupby("Item").agg(
        Total_Qty=("Quantity", "sum"),
        Total_Value=("Value", "sum"),
        Store_Count=("Store", "nunique"),
    ).reset_index().sort_values("Total_Qty", ascending=False)
    item_tot.columns = ["Item", "Total Quantity", "Total Value", "Stores Count"]
    sheets["Item Totals"] = item_tot
    # 5. Top 20 items by quantity
    top20 = item_tot.head(20)
    sheets["Top 20 Items by Qty"] = top20
    # 6. Top 10 items per store
    top_per_store = df.groupby(["Store", "Item"]).agg(Quantity=("Quantity", "sum")).reset_index()
    def _top_n(g):
        return g.nlargest(10, "Quantity")
    top10_store = top_per_store.groupby("Store", group_keys=False).apply(_top_n).reset_index(drop=True)
    sheets["Top 10 Items per Store"] = top10_store
    # 7. Month-wise if available
    if (month_col and month_col in consumption_df.columns) and df["Period"].nunique() > 1:
        month_tot = df.groupby("Period").agg(
            Total_Qty=("Quantity", "sum"),
            Total_Value=("Value", "sum"),
        ).reset_index()
        month_tot.columns = ["Period", "Total Quantity", "Total Value"]
        sheets["Month-wise Totals"] = month_tot
        pivot_month_store = df.pivot_table(values="Quantity", index="Period", columns="Store", aggfunc="sum", fill_value=0)
        pivot_month_store = pivot_month_store.reset_index()
        sheets["Month x Store (Qty)"] = pivot_month_store
    # 8. Raw data (sample/reference)
    raw_cols = ["Store", "Item", "Quantity", "Value", "Period"]
    raw_out = df[["Store", "Item", "Quantity", "Value", "Period"]].drop_duplicates()
    raw_out = raw_out.groupby(["Store", "Item", "Period"]).agg(Quantity=("Quantity", "sum"), Value=("Value", "sum")).reset_index()
    sheets["Raw Consumption Data"] = raw_out
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        used_sheet_names = set()
        for sheet_name, sdf in sheets.items():
            safe_name = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            base_name = safe_name
            idx = 1
            while safe_name.lower() in used_sheet_names:
                safe_name = (base_name[:28] + f"_{idx}")[:31]
                idx += 1
            used_sheet_names.add(safe_name.lower())
            sdf.to_excel(writer, sheet_name=safe_name, index=False)
            ws = writer.sheets[safe_name]
            for i, col in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[col].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_consumption_store_excel(consumption_df: pd.DataFrame, col_map: dict) -> bytes:
    """
    Build Excel with store-wise consumption analysis: Item×Store pivot, totals, top items by store, etc.
    col_map: store, item, qty, month (optional), value (optional)
    """
    if consumption_df is None or consumption_df.empty or not col_map:
        return None
    df = consumption_df.copy()
    store_col = col_map.get("store")
    item_col = col_map.get("item")
    qty_col = col_map.get("qty")
    month_col = col_map.get("month")
    value_col = col_map.get("value")
    if not store_col or not item_col or not qty_col:
        return None
    df["Store"] = df[store_col].astype(str).str.strip()
    df["Item"] = df[item_col].astype(str).str.strip()
    df["Quantity"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)
    df = df[df["Store"] != ""]
    df = df[df["Item"] != ""]
    if df.empty:
        return None
    if value_col:
        df["Value"] = pd.to_numeric(df[value_col], errors="coerce").fillna(0)
    else:
        df["Value"] = 0
    if month_col:
        df["Month"] = df[month_col].astype(str).str.strip()

    sheets = {}
    # 1. Item × Store pivot (Quantity)
    pivot_qty = pd.pivot_table(df, values="Quantity", index="Item", columns="Store", aggfunc="sum", fill_value=0)
    pivot_qty["Total"] = pivot_qty.sum(axis=1)
    pivot_qty = pivot_qty.sort_values("Total", ascending=False)
    pivot_qty = pivot_qty.reset_index()
    pivot_qty.insert(0, "S.No", range(1, len(pivot_qty) + 1))
    sheets["Item Store Qty Pivot"] = pivot_qty

    # 2. Item × Store pivot (Value) if available
    if value_col and df["Value"].sum() > 0:
        pivot_val = pd.pivot_table(df, values="Value", index="Item", columns="Store", aggfunc="sum", fill_value=0)
        pivot_val["Total"] = pivot_val.sum(axis=1)
        pivot_val = pivot_val.sort_values("Total", ascending=False)
        pivot_val = pivot_val.reset_index()
        pivot_val.insert(0, "S.No", range(1, len(pivot_val) + 1))
        sheets["Item Store Value Pivot"] = pivot_val

    # 3. Store totals
    store_totals = df.groupby("Store").agg(
        Total_Qty=("Quantity", "sum"),
        Total_Value=("Value", "sum"),
        Unique_Items=("Item", "nunique"),
    ).reset_index()
    store_totals = store_totals.sort_values("Total_Qty", ascending=False)
    store_totals.insert(0, "S.No", range(1, len(store_totals) + 1))
    sheets["Store Totals"] = store_totals

    # 4. Item totals
    item_totals = df.groupby("Item").agg(
        Total_Qty=("Quantity", "sum"),
        Total_Value=("Value", "sum"),
        Store_Count=("Store", "nunique"),
    ).reset_index()
    item_totals = item_totals.sort_values("Total_Qty", ascending=False)
    item_totals.insert(0, "S.No", range(1, len(item_totals) + 1))
    sheets["Item Totals"] = item_totals

    # 5. Top 10 items per store
    top_per_store = df.groupby(["Store", "Item"]).agg(Quantity=("Quantity", "sum"), Value=("Value", "sum")).reset_index()
    def _top10(g):
        return g.nlargest(10, "Quantity")
    top10 = top_per_store.groupby("Store", group_keys=False).apply(_top10).reset_index(drop=True)
    top10["Rank"] = top10.groupby("Store").cumcount() + 1
    top10 = top10[["Store", "Rank", "Item", "Quantity", "Value"]]
    sheets["Top 10 Items Per Store"] = top10

    # 6. Month-wise by store (if month available)
    if month_col and "Month" in df.columns and df["Month"].notna().any() and (df["Month"] != "").any():
        month_store = df.groupby(["Month", "Store"]).agg(Quantity=("Quantity", "sum"), Value=("Value", "sum")).reset_index()
        pivot_m = pd.pivot_table(month_store, values="Quantity", index="Month", columns="Store", aggfunc="sum", fill_value=0)
        pivot_m["Total"] = pivot_m.sum(axis=1)
        pivot_m = pivot_m.reset_index()
        sheets["Month Store Qty"] = pivot_m

    # 7. Raw detail
    raw_cols = ["Store", "Item", "Quantity"] + (["Value"] if value_col else []) + (["Month"] if month_col else [])
    raw_cols = [c for c in raw_cols if c in df.columns]
    sheets["Raw Data"] = df[raw_cols].sort_values(["Store", "Item"])

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        used_sheet_names = set()
        for sheet_name, sdf in sheets.items():
            safe_name = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            base_name = safe_name
            idx = 1
            while safe_name.lower() in used_sheet_names:
                safe_name = (base_name[:28] + f"_{idx}")[:31]
                idx += 1
            used_sheet_names.add(safe_name.lower())
            sdf.to_excel(writer, sheet_name=safe_name, index=False)
            ws = writer.sheets[safe_name]
            for i, col in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[col].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_consumption_store_excel(consumption_df: pd.DataFrame, col_map: dict) -> bytes:
    """Build Excel with item-wise consumption by store: pivot, totals, top items, month-wise if available."""
    df = consumption_df.copy()
    df["Store"] = df[col_map["store"]].astype(str).str.strip()
    df["Item"] = df[col_map["item"]].astype(str).str.strip()
    df["Qty"] = pd.to_numeric(df[col_map["qty"]], errors="coerce").fillna(0)
    df = df[(df["Store"] != "") & (df["Item"] != "") & (df["Qty"] != "")]
    if df.empty:
        return None
    has_month = col_map.get("month") and col_map["month"] in df.columns
    has_value = col_map.get("value") and col_map["value"] in df.columns
    if has_month:
        df["YearMonth"] = pd.to_datetime(df[col_map["month"]], errors="coerce", dayfirst=True).dt.to_period("M").astype(str)
    if has_value:
        df["Value"] = pd.to_numeric(df[col_map["value"]], errors="coerce").fillna(0)

    sheets = {}
    stores = sorted([s for s in df["Store"].unique() if s])
    # 1. Item x Store pivot (quantity)
    pivot_qty = pd.pivot_table(df, values="Qty", index="Item", columns="Store", aggfunc="sum", fill_value=0)
    pivot_qty["Total"] = pivot_qty.sum(axis=1)
    pivot_qty = pivot_qty.sort_values("Total", ascending=False).reset_index()
    pivot_qty.insert(0, "S.No", range(1, len(pivot_qty) + 1))
    sheets["Item by Store (Qty)"] = pivot_qty
    # 2. Store totals
    store_tot = df.groupby("Store").agg(
        Total_Qty=("Qty", "sum"),
        Unique_Items=("Item", "nunique"),
        Records=("Item", "count"),
    ).reset_index()
    if has_value:
        store_tot["Total_Value"] = df.groupby("Store")["Value"].sum().values
    store_tot = store_tot.sort_values("Total_Qty", ascending=False)
    store_tot.columns = ["Store", "Total Qty", "Unique Items", "Records"] + (["Total Value"] if has_value else [])
    sheets["Store Summary"] = store_tot[[c for c in store_tot.columns if c]]
    # 3. Top 20 items overall
    top_items = df.groupby("Item")["Qty"].sum().nlargest(20).reset_index()
    top_items.columns = ["Item", "Total Qty"]
    top_items.insert(0, "Rank", range(1, len(top_items) + 1))
    sheets["Top 20 Items"] = top_items
    # 4. Top 10 items per store
    def _top10(g):
        return g.nlargest(10, "Qty")[["Item", "Qty"]].assign(Rank=range(1, 11))
    top_per_store = df.groupby("Store", group_keys=False).apply(lambda g: _top10(g.reset_index(drop=True))).reset_index()
    if not top_per_store.empty:
        top_per_store = top_per_store.rename(columns={"Qty": "Quantity"})
        sheets["Top 10 Items per Store"] = top_per_store[["Store", "Rank", "Item", "Quantity"]]
    # 5. Month-wise if available
    if has_month and df["YearMonth"].notna().any():
        pivot_m = pd.pivot_table(df[df["YearMonth"].notna()], values="Qty", index="Item", columns="YearMonth", aggfunc="sum", fill_value=0)
        pivot_m["Total"] = pivot_m.sum(axis=1)
        pivot_m = pivot_m.sort_values("Total", ascending=False).reset_index().head(50)
        sheets["Item by Month (Top 50)"] = pivot_m
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        used = set()
        for sheet_name, sdf in sheets.items():
            safe = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            base, idx = safe, 1
            while safe.lower() in used:
                safe = (base[:28] + f"_{idx}")[:31]
                idx += 1
            used.add(safe.lower())
            sdf.to_excel(writer, sheet_name=safe, index=False)
            ws = writer.sheets[safe]
            for i, col in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[col].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_consumption_store_excel(consumption_raw: pd.DataFrame, cons_map: dict) -> bytes:
    """Build Excel with store-wise consumption analysis: Item x Store pivot, totals, top items, month-wise."""
    df = consumption_raw.copy()
    store_col = cons_map.get("store")
    item_col = cons_map.get("item")
    qty_col = cons_map.get("qty")
    month_col = cons_map.get("month")
    value_col = cons_map.get("value")
    if not store_col or not item_col or not qty_col or store_col not in df.columns or item_col not in df.columns or qty_col not in df.columns:
        return None
    df["Store"] = df[store_col].astype(str).str.strip()
    df["Item"] = df[item_col].astype(str).str.strip()
    df["Qty"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)
    df["Value"] = pd.to_numeric(df[value_col], errors="coerce").fillna(0) if value_col and value_col in df.columns else 0
    if month_col and month_col in df.columns:
        m_ser = pd.to_datetime(df[month_col], errors="coerce", dayfirst=True)
        df["YearMonth"] = m_ser.dt.to_period("M").astype(str)
    else:
        df["YearMonth"] = "All"
    df = df[(df["Store"] != "") & (df["Store"].str.lower() != "nan") & (df["Item"] != "") & (df["Item"].str.lower() != "nan")]
    if df.empty:
        return None
    sheets = {}
    # 1. Item x Store pivot (Quantity)
    pivot_qty = pd.pivot_table(df, values="Qty", index="Item", columns="Store", aggfunc="sum", fill_value=0)
    pivot_qty["Total"] = pivot_qty.sum(axis=1)
    pivot_qty = pivot_qty.sort_values("Total", ascending=False).reset_index()
    pivot_qty.insert(0, "S.No", range(1, len(pivot_qty) + 1))
    sheets["Item x Store (Qty)"] = pivot_qty
    # 2. Store totals
    store_totals = df.groupby("Store").agg(Total_Qty=("Qty", "sum"), Total_Value=("Value", "sum")).reset_index()
    store_totals = store_totals.sort_values("Total_Qty", ascending=False)
    store_totals.columns = ["Store", "Total Quantity", "Total Value"]
    sheets["Store Totals"] = store_totals
    # 3. Item totals
    item_totals = df.groupby("Item").agg(Total_Qty=("Qty", "sum"), Total_Value=("Value", "sum")).reset_index()
    item_totals = item_totals.sort_values("Total_Qty", ascending=False)
    item_totals.columns = ["Item", "Total Quantity", "Total Value"]
    sheets["Item Totals"] = item_totals
    # 4. Top 20 items by store
    top_per_store = df.groupby(["Store", "Item"]).agg(Qty=("Qty", "sum"), Value=("Value", "sum")).reset_index()
    def _top_n(g, n=20):
        return g.nlargest(n, "Qty")
    top20 = top_per_store.groupby("Store", group_keys=False).apply(lambda g: _top_n(g, 20)).reset_index(drop=True)
    top20 = top20.sort_values(["Store", "Qty"], ascending=[True, False])
    sheets["Top 20 Items Per Store"] = top20
    # 5. Month-wise if available
    if "YearMonth" in df.columns and df["YearMonth"].nunique() > 1:
        mw = df.groupby(["YearMonth", "Store", "Item"]).agg(Qty=("Qty", "sum"), Value=("Value", "sum")).reset_index()
        mw_pivot = pd.pivot_table(mw, values="Qty", index=["YearMonth", "Item"], columns="Store", aggfunc="sum", fill_value=0)
        mw_pivot = mw_pivot.reset_index()
        sheets["Month-wise Store Item"] = mw_pivot
    # 6. Summary
    summ = pd.DataFrame({
        "Metric": ["Stores", "Items", "Total Rows", "Total Quantity", "Total Value"],
        "Value": [
            df["Store"].nunique(),
            df["Item"].nunique(),
            len(df),
            int(df["Qty"].sum()),
            f"{df['Value'].sum():,.0f}" if df["Value"].sum() != 0 else "N/A",
        ],
    })
    sheets["Summary"] = summ
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        used = set()
        for sheet_name, sdf in sheets.items():
            safe = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            base, idx = safe, 1
            while safe.lower() in used:
                safe = (base[:28] + f"_{idx}")[:31]
                idx += 1
            used.add(safe.lower())
            sdf.to_excel(writer, sheet_name=safe, index=False)
            ws = writer.sheets[safe]
            for i, c in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[c].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def _build_item_unit_coverage_sheets(po_dedup: pd.DataFrame, col_map: dict) -> dict:
    """
    Item × Unit coverage: items bought at only one unit (exclusive), at all units, or at some units;
    central-tagged vs non-central. Summary + PO-level detail (deduped rows).
    """
    out = {}

    if not col_map.get("unit") or "Unit" not in po_dedup.columns:
        msg = (
            "Map Unit column to see item coverage (exclusive vs all units vs partial) and central vs non-central."
        )
        out["Item_Unit_Coverage_Summary"] = pd.DataFrame({"Note": [msg]})
        out["Item_Unit_Coverage_Detail"] = out["Item_Unit_Coverage_Summary"].copy()
        return out

    work = po_dedup.copy()
    work["Unit"] = work["Unit"].astype(str).str.strip()
    work["Item"] = work["Item"].astype(str).str.strip()
    work = work[(work["Unit"] != "") & (work["Item"] != "")]
    if work.empty:
        msg = "No rows with both Item and Unit populated — cannot compute unit coverage."
        out["Item_Unit_Coverage_Summary"] = pd.DataFrame({"Note": [msg]})
        out["Item_Unit_Coverage_Detail"] = out["Item_Unit_Coverage_Summary"].copy()
        return out

    def _cov_class(nu: int, n_all: int) -> str:
        if n_all <= 0 or nu <= 0:
            return ""
        if nu == 1:
            return "Exclusive_to_one_unit"
        if nu == n_all:
            return "All_units"
        return "Partial_some_units"

    n_all = int(work["Unit"].nunique())
    all_units_ref = ", ".join(sorted(work["Unit"].unique()))
    item_to_units = work.groupby("Item")["Unit"].apply(
        lambda s: sorted(set(str(x).strip() for x in s if str(x).strip() != ""))
    ).to_dict()

    agg_d = {
        "Total_Amount": ("Amount", "sum"),
        "Distinct_POs": ("PO_Number", "nunique"),
    }
    if "Category" in work.columns:
        agg_d["Category"] = ("Category", "first")
    if "Subcategory" in work.columns:
        agg_d["Subcategory"] = ("Subcategory", "first")
    summary = work.groupby("Item", as_index=False).agg(**agg_d)
    summary["Total_Amount"] = pd.to_numeric(summary["Total_Amount"], errors="coerce").round(2)
    summary["Units_Count"] = summary["Item"].map(lambda i: len(item_to_units.get(i, [])))
    summary["Units_List"] = summary["Item"].map(lambda i: ", ".join(item_to_units.get(i, [])))
    summary["Total_Units_In_Dataset"] = n_all
    summary["All_Units_In_File"] = all_units_ref
    summary["Coverage_Pct"] = (summary["Units_Count"] / n_all * 100).round(2) if n_all else 0.0
    summary["Coverage_Class"] = summary["Units_Count"].apply(lambda n: _cov_class(int(n), n_all))
    summary["Exclusive_To_Unit"] = summary.apply(
        lambda r: item_to_units[r["Item"]][0] if r["Units_Count"] == 1 else "",
        axis=1,
    )

    if "Is_Central" in work.columns:
        ca = work[work["Is_Central"]].groupby("Item")["Amount"].apply(
            lambda s: pd.to_numeric(s, errors="coerce").sum()
        )
        na = work[~work["Is_Central"]].groupby("Item")["Amount"].apply(
            lambda s: pd.to_numeric(s, errors="coerce").sum()
        )
        summary["Central_Amount"] = summary["Item"].map(ca).fillna(0).round(2)
        summary["Non_Central_Amount"] = summary["Item"].map(na).fillna(0).round(2)
        ic = work.groupby("Item")["Is_Central"]
        summary["Has_Central_Rows"] = summary["Item"].map(ic.max()).fillna(False)
        has_non = ic.apply(lambda s: bool((~s.fillna(False)).any()))
        summary["Has_Non_Central_Rows"] = summary["Item"].map(has_non).fillna(False)

        def _ex_kind(r):
            if r["Coverage_Class"] != "Exclusive_to_one_unit":
                return ""
            if r["Has_Central_Rows"] and not r["Has_Non_Central_Rows"]:
                return "central_tagged_only"
            if r["Has_Non_Central_Rows"] and not r["Has_Central_Rows"]:
                return "non_central_only"
            return "mixed_central_and_non_central"

        summary["Exclusive_Purchase_Kind"] = summary.apply(_ex_kind, axis=1)
    else:
        summary["Central_Amount"] = 0.0
        summary["Non_Central_Amount"] = summary["Total_Amount"]
        summary["Has_Central_Rows"] = False
        summary["Has_Non_Central_Rows"] = True
        summary["Exclusive_Purchase_Kind"] = ""

    cov_order = {"Exclusive_to_one_unit": 0, "Partial_some_units": 1, "All_units": 2}
    summary["_ord"] = summary["Coverage_Class"].map(cov_order).fillna(99)
    summary = summary.sort_values(["_ord", "Total_Amount"], ascending=[True, False]).drop(columns=["_ord"])
    summary.insert(0, "S.No", range(1, len(summary) + 1))
    out["Item_Unit_Coverage_Summary"] = summary

    detail = work.copy()
    detail["Units_For_Item"] = detail["Item"].map(lambda i: ", ".join(item_to_units.get(i, [])))
    detail["N_Units_For_Item"] = detail["Item"].map(lambda i: len(item_to_units.get(i, [])))
    detail["Coverage_Class"] = detail["N_Units_For_Item"].apply(lambda n: _cov_class(int(n), n_all))
    detail["Exclusive_To_Unit"] = np.where(detail["N_Units_For_Item"] == 1, detail["Unit"], "")
    detail["Total_Units_In_Dataset"] = n_all
    detail["All_Units_In_File"] = all_units_ref
    detail["Coverage_Pct"] = (detail["N_Units_For_Item"] / n_all * 100).round(2) if n_all else 0.0
    if "Is_Central" in detail.columns:
        detail["Row_Central_Tag"] = np.where(
            detail["Is_Central"].fillna(False),
            "central_tagged",
            "non_central",
        )
    for c in ["Amount", "GRN_Value", "Quantity", "Rate"]:
        if c in detail.columns:
            detail[c] = pd.to_numeric(detail[c], errors="coerce").round(2)

    front = [
        "Coverage_Class",
        "N_Units_For_Item",
        "Units_For_Item",
        "Total_Units_In_Dataset",
        "All_Units_In_File",
        "Coverage_Pct",
        "Exclusive_To_Unit",
    ]
    if "Row_Central_Tag" in detail.columns:
        front.append("Row_Central_Tag")
    rest = [c for c in detail.columns if c not in front]
    detail = detail[front + rest]
    detail["_ord"] = detail["Coverage_Class"].map(cov_order).fillna(99)
    detail = detail.sort_values(
        ["_ord", "Item", "Unit", "PO_Number"],
        ascending=[True, True, True, True],
    ).drop(columns=["_ord"])

    out["Item_Unit_Coverage_Detail"] = detail
    return out


def _parse_store_unit_mapping(mapping_str: str) -> dict:
    """Parse 'HitechCity=HTC, Secunderabad=SEC' into lookup (case-insensitive keys)."""
    out = {}
    if not mapping_str or not str(mapping_str).strip():
        return out
    for part in str(mapping_str).split(","):
        part = part.strip()
        if "=" not in part:
            continue
        loc, code = part.split("=", 1)
        loc, code = loc.strip(), code.strip()
        if loc and code:
            out[loc] = code
            out[loc.upper()] = code
            out[loc.title()] = code
    return out


def _build_central_procurement_sheets(
    po_dedup: pd.DataFrame,
    col_map: dict,
    consumption_raw: pd.DataFrame = None,
    consumption_col_map: dict = None,
) -> dict:
    """Central procurement (hub buying) totals and tentative branch allocation from consumption or proxies."""
    out = {}
    LAKH = 1e5
    if "Is_Central" not in po_dedup.columns:
        return out
    cen = po_dedup[po_dedup["Is_Central"]].copy()
    kw_str = col_map.get("central_purchase_keywords") or "Central Purchase,central procurement"
    cu = col_map.get("central_buying_unit")
    cu_s = str(cu).strip().upper() if cu else ""

    def _fallback_shares():
        non = po_dedup[~po_dedup["Is_Central"]]
        shares = None
        method = ""
        if "Unit" in non.columns:
            non_u = non[non["Unit"].astype(str).str.strip() != ""]
            if non_u["Amount"].sum() > 0:
                unit_amt = non_u.groupby("Unit")["Amount"].sum()
                if cu_s:
                    unit_amt = unit_amt[unit_amt.index.astype(str).str.upper() != cu_s]
                if len(unit_amt) > 0 and unit_amt.sum() > 0:
                    shares = unit_amt / unit_amt.sum()
                    method = "Branch share of non-central purchase (proxy)"
        if shares is None or shares.empty:
            units = po_dedup["Unit"].astype(str).str.strip()
            uu = sorted([u for u in units.unique() if u and str(u).lower() != "nan"])
            if cu_s:
                uu = [u for u in uu if str(u).strip().upper() != cu_s]
            if len(uu) == 0:
                uu = sorted([u for u in units.unique() if u and str(u).lower() != "nan"])
            if len(uu) > 0:
                shares = pd.Series([1.0 / len(uu)] * len(uu), index=uu)
                method = "Equal split across branches (no consumption / no non-central mix)"
            else:
                shares = pd.Series([1.0], index=["(unknown)"])
                method = "Single bucket (no branch codes)"
        return shares, method

    if cen.empty:
        out["Central Procurement"] = pd.DataFrame({
            "Note": [
                "No rows tagged as central purchase. Map Subcategory or set keywords in Central procurement expander; optionally set central buying unit code."
            ]
        })
        return out

    tot_amt = float(cen["Amount"].sum())
    tot_grn = float(cen["GRN_Value"].sum()) if "GRN_Value" in cen.columns else np.nan
    tot_po = int(cen["PO_Number"].nunique())
    n_items = int(cen["Item"].nunique())

    summ = pd.DataFrame([{
        "Central_PO_Value": tot_amt,
        "Central_GRN_Value": tot_grn,
        "Central_PO_Value_Lakhs": round(tot_amt / LAKH, 0),
        "Distinct_POs": tot_po,
        "Distinct_Items": n_items,
        "Keywords_used": kw_str,
        "Central_buying_unit_filter": cu or "",
    }])

    by_item = cen.groupby("Item", as_index=False).agg(
        Amount=("Amount", "sum"),
        Qty=("Quantity", "sum"),
        PO_Count=("PO_Number", "nunique"),
    ).sort_values("Amount", ascending=False)
    by_item["Amount_Lakhs"] = (by_item["Amount"] / LAKH).round(0)
    by_item.insert(0, "S.No", range(1, len(by_item) + 1))
    out["Central Purchase by Item"] = by_item

    detail_cols = [c for c in ["PO_Number", "YearMonth", "Unit", "Item", "Category", "Subcategory", "Amount", "Quantity", "Vendor", "GRN_Count"] if c in cen.columns]
    det = cen[detail_cols].sort_values(["Amount"], ascending=False).reset_index(drop=True)
    det.insert(0, "S.No", range(1, len(det) + 1))
    out["Central Purchase PO Detail"] = det

    shares = None
    alloc_method = ""
    if (
        consumption_raw is not None
        and consumption_col_map
        and consumption_col_map.get("store")
        and consumption_col_map.get("item")
        and consumption_col_map.get("qty")
    ):
        try:
            cdf = consumption_raw.copy()
            s_col = consumption_col_map["store"]
            i_col = consumption_col_map["item"]
            q_col = consumption_col_map["qty"]
            cdf["Store"] = cdf[s_col].astype(str).str.strip()
            cdf["Item"] = cdf[i_col].astype(str).str.strip()
            cdf["Cons_Qty"] = pd.to_numeric(cdf[q_col], errors="coerce").fillna(0)
            map_str = col_map.get("central_cons_store_to_unit") or ""
            umap = _parse_store_unit_mapping(map_str)
            cdf["Unit"] = cdf["Store"].map(
                lambda x: umap.get(str(x).strip()) or umap.get(str(x).strip().upper()) or str(x).strip()
            )
            cdf = cdf[(cdf["Store"] != "") & (cdf["Item"] != "")]
            central_items = set(cen["Item"].astype(str).str.strip().str.lower())
            cdf["Item_k"] = cdf["Item"].str.lower()
            cons_c = cdf[cdf["Item_k"].isin(central_items)]
            use_df = cons_c if cons_c["Cons_Qty"].sum() > 0 else cdf
            alloc_method = (
                "Consumption qty (central purchase items only)"
                if cons_c["Cons_Qty"].sum() > 0
                else "Consumption qty (all items)"
            )
            shares = use_df.groupby("Unit")["Cons_Qty"].sum()
            shares = shares[shares > 0]
            if shares.sum() > 0:
                shares = shares / shares.sum()
            else:
                shares = None
        except Exception:
            shares = None
        if shares is None or shares.empty:
            shares, alloc_method = _fallback_shares()
    else:
        shares, alloc_method = _fallback_shares()

    alloc = pd.DataFrame({
        "Branch": shares.index.astype(str),
        "Share_pct": (shares.values * 100).round(0),
        "Tentative_central_value": tot_amt * shares.values,
        "Tentative_central_Lakhs": (tot_amt * shares.values / LAKH).round(0),
    })
    alloc["Allocation_method"] = alloc_method
    alloc.insert(0, "S.No", range(1, len(alloc) + 1))
    out["Central Tentative Allocation"] = alloc

    summ["Allocation_method_note"] = alloc_method
    out["Central Procurement Summary"] = summ

    if (
        consumption_raw is not None
        and consumption_col_map
        and consumption_col_map.get("store")
        and consumption_col_map.get("item")
        and consumption_col_map.get("qty")
    ):
        try:
            cdf = consumption_raw.copy()
            s_col = consumption_col_map["store"]
            i_col = consumption_col_map["item"]
            q_col = consumption_col_map["qty"]
            cdf["Store"] = cdf[s_col].astype(str).str.strip()
            cdf["Item"] = cdf[i_col].astype(str).str.strip()
            cdf["Cons_Qty"] = pd.to_numeric(cdf[q_col], errors="coerce").fillna(0)
            map_str = col_map.get("central_cons_store_to_unit") or ""
            umap = _parse_store_unit_mapping(map_str)
            cdf["Unit"] = cdf["Store"].map(
                lambda x: umap.get(str(x).strip()) or umap.get(str(x).strip().upper()) or str(x).strip()
            )
            cdf = cdf[(cdf["Store"] != "") & (cdf["Item"] != "")]
            item_amt = cen.groupby("Item")["Amount"].sum()
            rows = []
            for it, amt_i in item_amt.items():
                if amt_i <= 0:
                    continue
                cons_sub = cdf[cdf["Item"].str.strip().str.lower() == str(it).strip().lower()]
                q_by_u = cons_sub.groupby("Unit")["Cons_Qty"].sum()
                if q_by_u.sum() > 0:
                    q_by_u = q_by_u / q_by_u.sum()
                    for br, sh in q_by_u.items():
                        rows.append({
                            "Item": it,
                            "Branch": br,
                            "Cons_Qty_share": round(float(sh) * 100, 0),
                            "Tentative_amt": round(float(amt_i * sh), 0),
                            "Tentative_amt_Lakhs": round(float(amt_i * sh / LAKH), 0),
                            "Note": "item-level consumption",
                        })
                else:
                    for br, sh in shares.items():
                        rows.append({
                            "Item": it,
                            "Branch": br,
                            "Cons_Qty_share": round(float(sh) * 100, 0),
                            "Tentative_amt": round(float(amt_i * sh), 0),
                            "Tentative_amt_Lakhs": round(float(amt_i * sh / LAKH), 0),
                            "Note": "no item consumption: overall branch share",
                        })
            if rows:
                ib = pd.DataFrame(rows)
                ib.insert(0, "S.No", range(1, len(ib) + 1))
                out["Central Item Branch Proxy"] = ib
        except Exception:
            pass

    return out


def _build_amc_sub_inventory_expenditure(
    po_dedup: pd.DataFrame,
    col_map: dict,
    consumption_raw: pd.DataFrame = None,
    consumption_col_map: dict = None,
) -> dict:
    """
    AMC, Subscription & Other spend vs inventory (consumption) by Unit and optional Department.
    Spend groups match Maintenance/Subscription analysis (Category + Order_Type AMC).
    Purchase is allocated to departments using consumption qty/value shares within each Unit+Spend_Group.
    """
    out = {}
    LAKH = 1e5

    def _sg_from_cat(cat: str) -> str:
        u = str(cat).upper()
        if re.search(r"MAINT|AMC", u):
            return "AMC & Maintenance"
        if re.search(r"SUBSCRIPTION|RENEWAL", u):
            return "Subscription & Renewals"
        return "Other"

    def _sg_from_row(r: pd.Series) -> str:
        s = _sg_from_cat(str(r.get("Category", "")))
        if s != "Other":
            return s
        if "Order_Type" in po_dedup.columns:
            ot = str(r.get("Order_Type", "")).upper().strip()
            if ot == "AMC":
                return "AMC & Maintenance"
        return "Other"

    if "Category" not in po_dedup.columns or (po_dedup["Category"].astype(str).str.strip() == "").all():
        out["AMC Sub Inv vs Spend"] = pd.DataFrame({
            "Note": [
                "Map Category and Unit. Spend groups: AMC & Maintenance, Subscription & Renewals, Other (same rules as Maintenance/Subscription sheets)."
            ]
        })
        return out
    if "Unit" not in po_dedup.columns or (po_dedup["Unit"].astype(str).str.strip() == "").all():
        out["AMC Sub Inv vs Spend"] = pd.DataFrame({"Note": ["Map Unit column for unit-wise spend vs inventory."]})
        return out

    pc = po_dedup.copy()
    pc["Spend_Group"] = pc.apply(_sg_from_row, axis=1)
    spend_ug = pc[pc["Unit"].astype(str).str.strip() != ""].groupby(["Unit", "Spend_Group"], as_index=False).agg(
        Total_Purchase=("Amount", "sum"),
        Total_GRN=("GRN_Value", "sum"),
        PO_Count=("PO_Number", "nunique"),
    )
    if spend_ug.empty:
        out["AMC Sub Inv vs Spend"] = pd.DataFrame({
            "Note": ["No purchase rows with Unit mapped for AMC / Subscription / Other spend vs inventory."]
        })
        return out

    if consumption_raw is None or not consumption_col_map or not consumption_col_map.get("store") or not consumption_col_map.get("item") or not consumption_col_map.get("qty"):
        sp = spend_ug.rename(columns={"Total_Purchase": "Purchase_Amount", "Total_GRN": "GRN_Value"})
        sp["Purchase_Lakhs"] = (sp["Purchase_Amount"] / LAKH).round(0)
        sp["Inv_Qty"] = np.nan
        sp["Inv_Value"] = np.nan
        sp["Note"] = "Map consumption (Store, Item, Quantity) and Store→Unit in Central procurement for inventory by unit/dept."
        sp.insert(0, "S.No", range(1, len(sp) + 1))
        out["AMC Sub Inv vs Spend"] = sp
        return out

    try:
        ic = po_dedup.groupby("Item")["Category"].agg(lambda x: x.mode().iloc[0] if len(x.mode()) else x.iloc[0]).reset_index()
        ic.columns = ["Item", "Category"]
        ic["Item_k"] = ic["Item"].astype(str).str.strip().str.lower()
        ic["Spend_Group"] = ic["Category"].apply(_sg_from_cat)

        cdf = consumption_raw.copy()
        s_col = consumption_col_map["store"]
        i_col = consumption_col_map["item"]
        q_col = consumption_col_map["qty"]
        v_col = consumption_col_map.get("value")
        d_col = consumption_col_map.get("department")
        cdf["Store"] = cdf[s_col].astype(str).str.strip()
        cdf["Item"] = cdf[i_col].astype(str).str.strip()
        cdf["Cons_Qty"] = pd.to_numeric(cdf[q_col], errors="coerce").fillna(0)
        cdf["Cons_Value"] = pd.to_numeric(cdf[v_col], errors="coerce").fillna(0) if v_col and v_col in cdf.columns else 0.0
        if d_col and d_col in cdf.columns:
            cdf["Department"] = cdf[d_col].astype(str).str.strip()
            cdf.loc[cdf["Department"] == "", "Department"] = "(unassigned)"
        else:
            cdf["Department"] = "(all)"
        map_str = col_map.get("central_cons_store_to_unit") or ""
        umap = _parse_store_unit_mapping(map_str)
        cdf["Unit"] = cdf["Store"].map(
            lambda x: umap.get(str(x).strip()) or umap.get(str(x).strip().upper()) or str(x).strip()
        )
        cdf = cdf[(cdf["Store"] != "") & (cdf["Item"] != "")]
        cdf["Item_k"] = cdf["Item"].str.lower()
        cdf = cdf.merge(ic[["Item_k", "Spend_Group"]], on="Item_k", how="left")
        cdf["Spend_Group"] = cdf["Spend_Group"].fillna("Other")

        inv = cdf.groupby(["Unit", "Department", "Spend_Group"], as_index=False).agg(
            Inv_Qty=("Cons_Qty", "sum"),
            Inv_Value=("Cons_Value", "sum"),
        )

        rows = []
        spend_keys = set(zip(spend_ug["Unit"].astype(str).str.strip(), spend_ug["Spend_Group"]))

        for _, srow in spend_ug.iterrows():
            u = str(srow["Unit"]).strip()
            g = srow["Spend_Group"]
            S = float(srow["Total_Purchase"])
            inv_sub = inv[(inv["Unit"].astype(str).str.strip() == u) & (inv["Spend_Group"] == g)].copy()
            cats_in = pc[(pc["Unit"].astype(str).str.strip() == u) & (pc["Spend_Group"] == g)]["Category"].dropna().astype(str).unique()
            cat_str = " | ".join(sorted({c for c in cats_in if c and c.lower() != "nan"})[:8])

            if inv_sub.empty:
                rows.append({
                    "Unit": u,
                    "Department": "(no consumption)",
                    "Spend_Group": g,
                    "Categories_sample": cat_str,
                    "Inv_Qty": 0.0,
                    "Inv_Value": 0.0,
                    "Dept_inv_share_pct": 0.0,
                    "Allocated_Purchase": round(S, 0),
                    "Total_Purchase_Unit_Group": round(S, 0),
                    "Purchase_Lakhs": round(S / LAKH, 0),
                    "Spend_per_inv_qty": np.nan,
                    "Note": "no matching consumption for this Unit+Spend_Group",
                })
                continue

            inv_sub = inv_sub.reset_index(drop=True)
            tq = float(inv_sub["Inv_Qty"].sum())
            tv = float(inv_sub["Inv_Value"].sum())
            if tq > 0:
                inv_sub["alloc_w"] = inv_sub["Inv_Qty"] / tq
            elif tv > 0:
                inv_sub["alloc_w"] = inv_sub["Inv_Value"] / tv
            else:
                inv_sub["alloc_w"] = 1.0 / max(len(inv_sub), 1)

            for _, r in inv_sub.iterrows():
                alloc = S * float(r["alloc_w"])
                if tq > 0:
                    sh_pct = float(r["Inv_Qty"] / tq * 100)
                elif tv > 0:
                    sh_pct = float(r["Inv_Value"] / tv * 100)
                else:
                    sh_pct = round(100.0 / len(inv_sub), 0)
                iq = float(r["Inv_Qty"])
                rows.append({
                    "Unit": u,
                    "Department": r["Department"],
                    "Spend_Group": g,
                    "Categories_sample": cat_str,
                    "Inv_Qty": round(iq, 0),
                    "Inv_Value": round(float(r["Inv_Value"]), 0),
                    "Dept_inv_share_pct": round(sh_pct, 0),
                    "Allocated_Purchase": round(alloc, 0),
                    "Total_Purchase_Unit_Group": round(S, 0),
                    "Purchase_Lakhs": round(alloc / LAKH, 0),
                    "Spend_per_inv_qty": round(alloc / iq, 0) if iq > 0 else np.nan,
                    "Note": "allocated by inventory qty/value share within Unit+Spend_Group",
                })

        for _, r in inv.iterrows():
            key = (str(r["Unit"]).strip(), r["Spend_Group"])
            if key not in spend_keys:
                rows.append({
                    "Unit": r["Unit"],
                    "Department": r["Department"],
                    "Spend_Group": r["Spend_Group"],
                    "Categories_sample": "",
                    "Inv_Qty": round(float(r["Inv_Qty"]), 0),
                    "Inv_Value": round(float(r["Inv_Value"]), 0),
                    "Dept_inv_share_pct": np.nan,
                    "Allocated_Purchase": 0.0,
                    "Total_Purchase_Unit_Group": 0.0,
                    "Purchase_Lakhs": 0.0,
                    "Spend_per_inv_qty": np.nan,
                    "Note": "inventory only (no purchase in this Spend_Group at Unit)",
                })

        df_out = pd.DataFrame(rows)
        if df_out.empty:
            out["AMC Sub Inv vs Spend"] = spend_ug.copy()
            out["AMC Sub Inv vs Spend"]["Note"] = "Consumption merged but no rows produced."
            return out
        df_out = df_out.sort_values(["Unit", "Spend_Group", "Department"], kind="stable").reset_index(drop=True)
        df_out.insert(0, "S.No", range(1, len(df_out) + 1))
        out["AMC Sub Inv vs Spend"] = df_out
    except Exception as e:
        out["AMC Sub Inv vs Spend"] = pd.DataFrame({"Note": [f"Could not build AMC/Sub vs inventory: {str(e)[:120]}"]})

    return out


def build_purchase_vs_consumption_excel(
    df_raw: pd.DataFrame,
    col_map: dict,
    consumption_raw: pd.DataFrame,
    cons_map: dict,
    item_category_map: dict = None,
    cancelled_df: pd.DataFrame = None,
    cancelled_col_map: dict = None,
) -> bytes | None:
    """
    Excel: GRN-level purchase totals vs consumption, by Item, Unit, Category, Department.
    Purchase from main MIS upload (all GRN lines); consumption from consumption upload.
    """
    LAKH = 1e5
    req = ["date", "item", "po", "qty", "grn_value", "vendor"]
    if not all(col_map.get(k) and col_map[k] in df_raw.columns for k in req):
        return None
    if consumption_raw is None or consumption_raw.empty or not cons_map:
        return None
    store_c = cons_map.get("store")
    item_c = cons_map.get("item")
    qty_c = cons_map.get("qty")
    if not (store_c and item_c and qty_c) or store_c not in consumption_raw.columns or item_c not in consumption_raw.columns or qty_c not in consumption_raw.columns:
        return None

    df = df_raw.copy()
    df["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce")
    df = df.dropna(subset=["Date"])
    df["PO_Number"] = df[col_map["po"]].astype(str).str.strip()
    cancelled_po_numbers = set()
    if cancelled_df is not None and cancelled_col_map and not cancelled_df.empty:
        po_col = cancelled_col_map.get("po")
        if po_col and po_col in cancelled_df.columns:
            cancelled_po_numbers = set(cancelled_df[po_col].dropna().astype(str).str.strip().unique())
            cancelled_po_numbers.discard("")
            cancelled_po_numbers.discard("nan")
        if cancelled_po_numbers:
            df = df[~df["PO_Number"].isin(cancelled_po_numbers)]
    df["Item"] = df[col_map["item"]].astype(str).str.strip()
    df["Quantity"] = pd.to_numeric(df[col_map["qty"]], errors="coerce").fillna(0)
    df["GRN_Value"] = pd.to_numeric(df[col_map["grn_value"]], errors="coerce").fillna(0)
    if col_map.get("unit") and col_map["unit"] in df.columns:
        df["Unit"] = df[col_map["unit"]].astype(str).str.strip()
    else:
        df["Unit"] = ""
    if col_map.get("category") and col_map["category"] in df.columns:
        df["Category"] = df[col_map["category"]].astype(str).str.strip()
        rename_map = col_map.get("category_rename")
        if rename_map:
            for part in str(rename_map).split(","):
                part = part.strip()
                if "=" in part:
                    old_name, new_name = part.split("=", 1)
                    old_name, new_name = old_name.strip(), new_name.strip()
                    if old_name:
                        df["Category"] = df["Category"].replace(old_name, new_name, regex=False)
    else:
        df["Category"] = ""
    if item_category_map and len(item_category_map) > 0:
        item_lookup = df["Item"].str.strip().str.lower().map(item_category_map).fillna("")
        mask = (df["Category"].isna()) | (df["Category"].astype(str).str.strip() == "")
        df.loc[mask, "Category"] = item_lookup[mask]
    df = df[(df["Item"] != "") & (df["Item"].str.lower() != "nan")]
    if df.empty:
        return None

    def _item_key(s):
        return s.astype(str).str.strip().str.lower()

    cdf = consumption_raw.copy()
    cdf["Store"] = cdf[store_c].astype(str).str.strip()
    cdf["Item"] = cdf[item_c].astype(str).str.strip()
    cdf["Cons_Qty"] = pd.to_numeric(cdf[qty_c], errors="coerce").fillna(0)
    val_col = cons_map.get("value")
    if val_col and val_col in cdf.columns:
        cdf["Cons_Value"] = pd.to_numeric(cdf[val_col], errors="coerce").fillna(0)
    else:
        cdf["Cons_Value"] = 0.0
    dept_col = cons_map.get("department")
    if dept_col and dept_col in cdf.columns:
        cdf["Department"] = cdf[dept_col].astype(str).str.strip()
    else:
        cdf["Department"] = ""
    umap = _parse_store_unit_mapping(cons_map.get("unit_mapping") or "")
    cdf["Unit"] = cdf["Store"].map(lambda x: umap.get(str(x).strip()) or umap.get(str(x).strip().upper()) or str(x).strip())
    cdf = cdf[(cdf["Store"] != "") & (cdf["Item"] != "")]
    if cdf.empty:
        return None

    # --- Purchase (GRN-level) aggregates ---
    p_item = df.groupby("Item", as_index=False).agg(
        Pur_GRN_Qty=("Quantity", "sum"),
        Pur_GRN_Value=("GRN_Value", "sum"),
    )
    p_item["_k"] = _item_key(p_item["Item"])
    p_unit = df[df["Unit"] != ""].groupby("Unit", as_index=False).agg(
        Pur_GRN_Qty=("Quantity", "sum"),
        Pur_GRN_Value=("GRN_Value", "sum"),
    )
    p_cat = df[df["Category"].astype(str).str.strip() != ""].groupby("Category", as_index=False).agg(
        Pur_GRN_Qty=("Quantity", "sum"),
        Pur_GRN_Value=("GRN_Value", "sum"),
    )
    p_item_unit = df[(df["Unit"] != "")].groupby(["Item", "Unit"], as_index=False).agg(
        Pur_GRN_Qty=("Quantity", "sum"),
        Pur_GRN_Value=("GRN_Value", "sum"),
    )

    # Category from purchase for each item (for consumption rollup)
    item_to_cat = df.groupby("Item")["Category"].agg(lambda x: x.mode().iloc[0] if len(x.mode()) else x.iloc[0]).reset_index()
    item_to_cat.columns = ["Item", "Category"]
    cdf_cat = cdf.merge(item_to_cat, on="Item", how="left")
    cdf_cat["Category"] = cdf_cat["Category"].fillna("").astype(str).str.strip()

    c_item = cdf.groupby("Item", as_index=False).agg(Cons_Qty=("Cons_Qty", "sum"), Cons_Value=("Cons_Value", "sum"))
    c_item["_k"] = _item_key(c_item["Item"])
    c_unit = cdf.groupby("Unit", as_index=False).agg(Cons_Qty=("Cons_Qty", "sum"), Cons_Value=("Cons_Value", "sum"))
    c_cat = cdf_cat[cdf_cat["Category"] != ""].groupby("Category", as_index=False).agg(
        Cons_Qty=("Cons_Qty", "sum"), Cons_Value=("Cons_Value", "sum")
    )
    if c_cat.empty:
        c_cat = pd.DataFrame(columns=["Category", "Cons_Qty", "Cons_Value"])
    c_dept = cdf[cdf["Department"] != ""].groupby("Department", as_index=False).agg(
        Cons_Qty=("Cons_Qty", "sum"), Cons_Value=("Cons_Value", "sum")
    ) if "Department" in cdf.columns else pd.DataFrame(columns=["Department", "Cons_Qty", "Cons_Value"])

    # --- Item comparison (outer merge on normalized key) ---
    p_item_m = p_item.rename(columns={"Item": "Item_purchase"}).copy()
    c_item_m = c_item.rename(columns={"Item": "Item_consumption"}).copy()
    m_item = p_item_m.merge(c_item_m, on="_k", how="outer")
    m_item["Item"] = m_item["Item_purchase"].fillna(m_item["Item_consumption"])
    m_item = m_item.drop(columns=["Item_purchase", "Item_consumption"], errors="ignore")
    for c in ["Pur_GRN_Qty", "Pur_GRN_Value", "Cons_Qty", "Cons_Value"]:
        if c not in m_item.columns:
            m_item[c] = 0
    m_item["Pur_GRN_Value_lakhs"] = (m_item["Pur_GRN_Value"].fillna(0) / LAKH).round(0)
    m_item["Cons_Value_lakhs"] = (m_item["Cons_Value"].fillna(0) / LAKH).round(0)
    m_item["Gap_Qty"] = (m_item["Pur_GRN_Qty"].fillna(0) - m_item["Cons_Qty"].fillna(0)).round(0)
    m_item["Gap_Value_lakhs"] = ((m_item["Pur_GRN_Value"].fillna(0) - m_item["Cons_Value"].fillna(0)) / LAKH).round(0)
    m_item = m_item.drop(columns=["_k"], errors="ignore")
    m_item = m_item.sort_values("Pur_GRN_Value", ascending=False, na_position="last")
    m_item.insert(0, "S.No", range(1, len(m_item) + 1))

    # --- Unit comparison ---
    m_unit = p_unit.merge(c_unit, on="Unit", how="outer")
    for c in ["Pur_GRN_Qty", "Pur_GRN_Value", "Cons_Qty", "Cons_Value"]:
        if c not in m_unit.columns:
            m_unit[c] = 0
    m_unit["Pur_GRN_Value_lakhs"] = (m_unit["Pur_GRN_Value"].fillna(0) / LAKH).round(0)
    m_unit["Cons_Value_lakhs"] = (m_unit["Cons_Value"].fillna(0) / LAKH).round(0)
    m_unit["Gap_Qty"] = (m_unit["Pur_GRN_Qty"].fillna(0) - m_unit["Cons_Qty"].fillna(0)).round(0)
    m_unit["Gap_Value_lakhs"] = ((m_unit["Pur_GRN_Value"].fillna(0) - m_unit["Cons_Value"].fillna(0)) / LAKH).round(0)
    m_unit = m_unit.sort_values("Pur_GRN_Value", ascending=False, na_position="last")
    m_unit.insert(0, "S.No", range(1, len(m_unit) + 1))

    # --- Category comparison ---
    m_cat = p_cat.merge(c_cat, on="Category", how="outer")
    for c in ["Pur_GRN_Qty", "Pur_GRN_Value", "Cons_Qty", "Cons_Value"]:
        if c not in m_cat.columns:
            m_cat[c] = 0
    m_cat["Pur_GRN_Value_lakhs"] = (m_cat["Pur_GRN_Value"].fillna(0) / LAKH).round(0)
    m_cat["Cons_Value_lakhs"] = (m_cat["Cons_Value"].fillna(0) / LAKH).round(0)
    m_cat["Gap_Qty"] = (m_cat["Pur_GRN_Qty"].fillna(0) - m_cat["Cons_Qty"].fillna(0)).round(0)
    m_cat["Gap_Value_lakhs"] = ((m_cat["Pur_GRN_Value"].fillna(0) - m_cat["Cons_Value"].fillna(0)) / LAKH).round(0)
    m_cat = m_cat.sort_values("Pur_GRN_Value", ascending=False, na_position="last")
    m_cat.insert(0, "S.No", range(1, len(m_cat) + 1))

    # --- Unit x Item (detail) ---
    c_item_unit = cdf.groupby(["Item", "Unit"], as_index=False).agg(Cons_Qty=("Cons_Qty", "sum"), Cons_Value=("Cons_Value", "sum"))
    m_iu = p_item_unit.merge(c_item_unit, on=["Item", "Unit"], how="outer")
    for c in ["Pur_GRN_Qty", "Pur_GRN_Value", "Cons_Qty", "Cons_Value"]:
        if c not in m_iu.columns:
            m_iu[c] = 0
    m_iu["Pur_GRN_Value_lakhs"] = (m_iu["Pur_GRN_Value"].fillna(0) / LAKH).round(0)
    m_iu["Cons_Value_lakhs"] = (m_iu["Cons_Value"].fillna(0) / LAKH).round(0)
    m_iu["Gap_Qty"] = (m_iu["Pur_GRN_Qty"].fillna(0) - m_iu["Cons_Qty"].fillna(0)).round(0)
    m_iu = m_iu.sort_values("Pur_GRN_Value", ascending=False, na_position="last")
    m_iu.insert(0, "S.No", range(1, len(m_iu) + 1))

    # --- Department (consumption-led; purchase has no dept — show total purchase ref) ---
    tot_pur_v = df["GRN_Value"].sum()
    tot_pur_q = df["Quantity"].sum()
    if not c_dept.empty:
        c_dept = c_dept.copy()
        c_dept["Cons_Value_lakhs"] = (c_dept["Cons_Value"] / LAKH).round(0)
        c_dept["Note"] = "Purchase total (all GRNs, lakhs): " + f"{tot_pur_v / LAKH:.0f}"
        c_dept.insert(0, "S.No", range(1, len(c_dept) + 1))
    else:
        c_dept = pd.DataFrame({
            "Note": ["Map Department on consumption file, or use Unit/Store columns for unit split."],
            "Total_Purchase_GRN_Value_lakhs": [round(tot_pur_v / LAKH, 0)],
            "Total_Purchase_GRN_Qty": [round(tot_pur_q, 0)],
        })

    summ = pd.DataFrame(
        [
            {"Metric": "Purchase GRN rows (after excluding cancelled POs if any)", "Value": len(df)},
            {"Metric": "Purchase GRN Qty (total)", "Value": f"{float(df['Quantity'].sum()):,.0f}"},
            {"Metric": "Purchase GRN Value (₹ total)", "Value": f"{float(df['GRN_Value'].sum()):,.0f}"},
            {"Metric": "Purchase GRN Value (lakhs)", "Value": f"{float(df['GRN_Value'].sum()) / LAKH:,.0f}"},
            {"Metric": "Consumption rows", "Value": len(cdf)},
            {"Metric": "Consumption Qty (total)", "Value": f"{float(cdf['Cons_Qty'].sum()):,.0f}"},
            {"Metric": "Consumption Value (₹ total)", "Value": f"{float(cdf['Cons_Value'].sum()):,.0f}"},
            {"Metric": "Items matched (item name, case-insensitive)", "Value": len(set(p_item["_k"]) & set(c_item["_k"]))},
        ]
    )

    sheets = {
        "Summary": summ,
        "Item Purchase vs Cons": m_item,
        "Unit Purchase vs Cons": m_unit,
        "Category Purchase vs Cons": m_cat,
        "Item Unit Detail": m_iu,
        "Dept Consumption": c_dept,
    }

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        used = set()
        for sheet_name, sdf in sheets.items():
            safe = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            base, idx = safe, 1
            while safe.lower() in used:
                safe = (base[:28] + f"_{idx}")[:31]
                idx += 1
            used.add(safe.lower())
            sdf.to_excel(writer, sheet_name=safe, index=False)
            ws = writer.sheets[safe]
            for i, c in enumerate(sdf.columns):
                try:
                    w = min(45, max(12, sdf[c].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def _raw_to_po_deduped(df_raw: pd.DataFrame, col_map: dict, use_sum_amount: bool = False) -> pd.DataFrame:
    """Convert raw purchase data to PO-deduped format. Returns None if invalid."""
    if df_raw is None or df_raw.empty:
        return None
    req = ["date", "item", "po", "qty", "grn_value", "vendor"]
    for k in req:
        if not col_map.get(k) or col_map[k] not in df_raw.columns:
            return None
    df = df_raw.copy()
    df["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce")
    df = df.dropna(subset=["Date"])
    if df.empty:
        return None
    df["PO_Number"] = df[col_map["po"]].astype(str).str.strip()
    df["Item"] = df[col_map["item"]].astype(str).str.strip()
    df["Vendor"] = df[col_map["vendor"]].astype(str).str.strip() if col_map.get("vendor") else ""
    df["Quantity"] = pd.to_numeric(df[col_map["qty"]], errors="coerce").fillna(0)
    df["GRN_Value"] = pd.to_numeric(df[col_map["grn_value"]], errors="coerce").fillna(0)
    if col_map.get("po_amount") and col_map["po_amount"] in df.columns:
        df["PO_Amount"] = pd.to_numeric(df[col_map["po_amount"]], errors="coerce").fillna(df["GRN_Value"])
    else:
        df["PO_Amount"] = df["GRN_Value"]
    df["Amount"] = df["PO_Amount"]
    df["YearMonth"] = df["Date"].dt.to_period("M").astype(str)
    df["Category"] = df[col_map["category"]].astype(str).str.strip() if col_map.get("category") and col_map["category"] in df.columns else ""
    df["Unit"] = df[col_map["unit"]].astype(str).str.strip() if col_map.get("unit") and col_map["unit"] in df.columns else ""
    amt_agg = "sum" if use_sum_amount else "first"
    qty_grn_agg = "sum" if use_sum_amount else "first"
    agg_dict = {"Date": "first", "Item": "first", "Vendor": "first", "Quantity": qty_grn_agg, "GRN_Value": qty_grn_agg,
                "Amount": amt_agg, "YearMonth": "first", "Category": "first", "Unit": "first"}
    po_dedup = df.groupby("PO_Number").agg(agg_dict).reset_index()
    grn_count = df.groupby("PO_Number").size().reset_index(name="GRN_Count")
    po_dedup = po_dedup.merge(grn_count, on="PO_Number", how="left")
    return po_dedup


def _date_to_fy(dt_series, fy_start_month=4):
    """Convert datetime series to FY label. FY starts in month fy_start_month (4=April). FY24-25 = Apr 2024 to Mar 2025."""
    if dt_series is None or len(dt_series) == 0:
        return pd.Series(dtype=str)
    s = pd.Series(dt_series) if not isinstance(dt_series, pd.Series) else dt_series
    years = s.dt.year
    months = s.dt.month
    fy_year = np.where(months >= fy_start_month, years, years - 1)
    fy_year = pd.Series(fy_year, index=s.index)
    next_year = fy_year + 1
    return (fy_year % 100).astype(int).astype(str).str.zfill(2) + "-" + (next_year % 100).astype(int).astype(str).str.zfill(2)


def _fy_month_index(dt):
    """Position within Indian FY (Apr–Mar): Apr=1 … Mar=12. Used to align months across FYs."""
    if pd.isna(dt):
        return np.nan
    m = pd.Timestamp(dt).month
    return m - 3 if m >= 4 else m + 9


_FY_MONTH_LABELS = {
    1: "Apr", 2: "May", 3: "Jun", 4: "Jul", 5: "Aug", 6: "Sep",
    7: "Oct", 8: "Nov", 9: "Dec", 10: "Jan", 11: "Feb", 12: "Mar",
}


def build_fy_comparison_excel(po_deduped: pd.DataFrame = None, col_map: dict = None,
                               df_fy1_raw: pd.DataFrame = None, df_fy2_raw: pd.DataFrame = None,
                               fy1: str = None, fy2: str = None,
                               consumption_raw: pd.DataFrame = None, consumption_col_map: dict = None,
                               use_sum_amount: bool = False) -> bytes:
    """
    Build Excel comparing two FYs. Either:
    - po_deduped + fy1/fy2 (single file with multiple FYs), or
    - df_fy1_raw + df_fy2_raw + col_map + fy1 + fy2 (two separate FY files).
    """
    df = None
    if df_fy1_raw is not None and df_fy2_raw is not None and col_map:
        # Two separate FY files
        pd1 = _raw_to_po_deduped(df_fy1_raw, col_map, use_sum_amount)
        pd2 = _raw_to_po_deduped(df_fy2_raw, col_map, use_sum_amount)
        if pd1 is None or pd1.empty or pd2 is None or pd2.empty:
            return None
        fy1 = fy1 or "FY1"
        fy2 = fy2 or "FY2"
        pd1["FY"] = fy1
        pd2["FY"] = fy2
        df = pd.concat([pd1, pd2], ignore_index=True)
    elif po_deduped is not None and not po_deduped.empty and "Date" in po_deduped.columns and "Item" in po_deduped.columns:
        # Single file with multiple FYs
        df = po_deduped.copy()
        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
        df = df.dropna(subset=["Date"])
        if df.empty:
            return None
        df["FY"] = _date_to_fy(df["Date"]).apply(lambda x: f"FY{x}" if pd.notna(x) and x else "")
        df = df[df["FY"] != ""]
        if df.empty:
            return None
        available_fys = sorted(df["FY"].unique())
        if not available_fys:
            return None
        if fy1 is None or fy1 not in available_fys:
            fy1 = available_fys[-2] if len(available_fys) >= 2 else available_fys[0]
        if fy2 is None or fy2 not in available_fys:
            fy2 = available_fys[-1]
        if fy1 == fy2:
            oth = [f for f in available_fys if f != fy1]
            fy2 = oth[0] if oth else fy1
        df = df[df["FY"].isin([fy1, fy2])]
    if df is None or df.empty:
        return None

    # Consumption by Item and FY; by Month and FY (if month available)
    cons_by_item_fy = None
    cons_by_month_fy = None
    if consumption_raw is not None and consumption_col_map and consumption_col_map.get("item") and consumption_col_map.get("qty"):
        item_col = consumption_col_map["item"]
        qty_col = consumption_col_map["qty"]
        month_col = consumption_col_map.get("month")
        if item_col in consumption_raw.columns and qty_col in consumption_raw.columns:
            cdf = consumption_raw.copy()
            cdf["Item"] = cdf[item_col].astype(str).str.strip()
            cdf["Qty"] = pd.to_numeric(cdf[qty_col], errors="coerce").fillna(0)
            cdf = cdf[(cdf["Item"] != "") & (cdf["Item"].str.lower() != "nan")]
            if month_col and month_col in cdf.columns:
                m_ser = pd.to_datetime(cdf[month_col], errors="coerce", dayfirst=True)
                cdf["FY"] = _date_to_fy(m_ser).apply(lambda x: f"FY{x}" if pd.notna(x) and x else "")
                cdf = cdf[cdf["FY"].isin([fy1, fy2])]
                if not cdf.empty:
                    cons_by_item_fy = cdf.groupby(["Item", "FY"]).agg(Consumption_Qty=("Qty", "sum")).reset_index()
                    cdf["FY_Month"] = pd.to_datetime(cdf[month_col], errors="coerce", dayfirst=True).apply(_fy_month_index)
                    cdf_m = cdf[cdf["FY_Month"].notna()]
                    if not cdf_m.empty:
                        cons_by_month_fy = cdf_m.groupby(["FY", "FY_Month"]).agg(Consumption_Qty=("Qty", "sum")).reset_index()

    # 1. Item FY Comparison Summary
    d1 = df[df["FY"] == fy1].groupby("Item").agg(
        FY1_PO_Count=("PO_Number", "nunique"),
        FY1_Total_Qty=("Quantity", "sum"),
        FY1_Total_Amount=("Amount", "sum"),
        FY1_Months=("YearMonth", lambda x: ", ".join(sorted(x.dropna().astype(str).unique()))),
    ).reset_index()
    d2 = df[df["FY"] == fy2].groupby("Item").agg(
        FY2_PO_Count=("PO_Number", "nunique"),
        FY2_Total_Qty=("Quantity", "sum"),
        FY2_Total_Amount=("Amount", "sum"),
        FY2_Months=("YearMonth", lambda x: ", ".join(sorted(x.dropna().astype(str).unique()))),
    ).reset_index()
    all_items = set(d1["Item"].unique()) | set(d2["Item"].unique())
    summary = pd.DataFrame({"Item": list(all_items)})
    summary = summary.merge(d1, on="Item", how="left").merge(d2, on="Item", how="left")
    for c in ["FY1_PO_Count", "FY1_Total_Qty", "FY1_Total_Amount", "FY2_PO_Count", "FY2_Total_Qty", "FY2_Total_Amount"]:
        if c in summary.columns:
            summary[c] = summary[c].fillna(0)
    for c in ["FY1_Months", "FY2_Months"]:
        if c in summary.columns:
            summary[c] = summary[c].fillna("").astype(str)
    if "Category" in df.columns:
        cat_map = df.groupby("Item")["Category"].first().reset_index()
        summary = summary.merge(cat_map, on="Item", how="left")
        summary["Category"] = summary["Category"].fillna("")
        summary = summary.rename(columns={
            "FY1_PO_Count": f"{fy1}_PO_Count", "FY1_Total_Qty": f"{fy1}_Total_Qty", "FY1_Total_Amount": f"{fy1}_Total_Amount", "FY1_Months": f"{fy1}_Months_Purchased",
            "FY2_PO_Count": f"{fy2}_PO_Count", "FY2_Total_Qty": f"{fy2}_Total_Qty", "FY2_Total_Amount": f"{fy2}_Total_Amount", "FY2_Months": f"{fy2}_Months_Purchased",
        })
    else:
        summary = summary.rename(columns={
            "FY1_PO_Count": f"{fy1}_PO_Count", "FY1_Total_Qty": f"{fy1}_Total_Qty", "FY1_Total_Amount": f"{fy1}_Total_Amount", "FY1_Months": f"{fy1}_Months_Purchased",
            "FY2_PO_Count": f"{fy2}_PO_Count", "FY2_Total_Qty": f"{fy2}_Total_Qty", "FY2_Total_Amount": f"{fy2}_Total_Amount", "FY2_Months": f"{fy2}_Months_Purchased",
        })
    if cons_by_item_fy is not None and not cons_by_item_fy.empty:
        c1 = cons_by_item_fy[cons_by_item_fy["FY"] == fy1][["Item", "Consumption_Qty"]].rename(columns={"Consumption_Qty": f"{fy1}_Consumption_Qty"})
        c2 = cons_by_item_fy[cons_by_item_fy["FY"] == fy2][["Item", "Consumption_Qty"]].rename(columns={"Consumption_Qty": f"{fy2}_Consumption_Qty"})
        summary = summary.merge(c1, on="Item", how="left").merge(c2, on="Item", how="left")
        summary[f"{fy1}_Consumption_Qty"] = summary[f"{fy1}_Consumption_Qty"].fillna(0)
        summary[f"{fy2}_Consumption_Qty"] = summary[f"{fy2}_Consumption_Qty"].fillna(0)
    # Pattern
    def _pattern(row):
        a1, a2 = row.get(f"{fy1}_Total_Amount", 0) or 0, row.get(f"{fy2}_Total_Amount", 0) or 0
        q1, q2 = row.get(f"{fy1}_Total_Qty", 0) or 0, row.get(f"{fy2}_Total_Qty", 0) or 0
        if a1 == 0 and a2 > 0:
            return "New in " + fy2
        if a1 > 0 and a2 == 0:
            return "Stopped in " + fy2
        if a1 == 0 and a2 == 0:
            return "No purchase"
        if a2 > a1 * 1.1:
            return "Increasing"
        if a2 < a1 * 0.9:
            return "Decreasing"
        return "Steady"
    summary["Purchase_Pattern"] = summary.apply(_pattern, axis=1)
    summary = summary.sort_values(by=f"{fy2}_Total_Amount", ascending=False)
    summary.insert(0, "S.No", range(1, len(summary) + 1))
    sheets = {"Item FY Comparison": summary}

    # 2. Purchase Detail by FY (when and how many times - transaction level)
    detail = df[df["FY"].isin([fy1, fy2])][["Item", "FY", "Date", "PO_Number", "Quantity", "Amount", "YearMonth"]].copy()
    if "Category" in df.columns:
        detail = detail.merge(df[["Item", "Category"]].drop_duplicates("Item"), on="Item", how="left")
    detail = detail.sort_values(["Item", "FY", "Date"])
    detail["Date"] = detail["Date"].dt.strftime("%Y-%m-%d")
    detail = detail.rename(columns={"YearMonth": "Month", "Amount": "PO_Value"})
    sheets["Purchase Detail by FY"] = detail

    # 2b. Month-wise FY comparison (Apr–Mar aligned: same row = same position in each FY)
    _dfx = df.copy()
    _dfx["FY_Month"] = _dfx["Date"].apply(_fy_month_index)
    _dfx = _dfx[_dfx["FY_Month"].notna()]
    if not _dfx.empty:
        _dfx["FY_Month_Label"] = _dfx["FY_Month"].map(_FY_MONTH_LABELS)
        agg_kw = {
            "Purchase_Amount": ("Amount", "sum"),
            "Purchase_Qty": ("Quantity", "sum"),
            "PO_Count": ("PO_Number", "nunique"),
        }
        if "GRN_Value" in _dfx.columns:
            agg_kw["GRN_Value"] = ("GRN_Value", "sum")
        mw = _dfx.groupby(["FY", "FY_Month", "FY_Month_Label"]).agg(**agg_kw).reset_index()
        labels = mw.drop_duplicates("FY_Month")[["FY_Month", "FY_Month_Label"]].sort_values("FY_Month")
        amt_p = mw.pivot(index="FY_Month", columns="FY", values="Purchase_Amount")
        amt_p.columns = [f"{c}_Pur_Amount" for c in amt_p.columns]
        qty_p = mw.pivot(index="FY_Month", columns="FY", values="Purchase_Qty")
        qty_p.columns = [f"{c}_Pur_Qty" for c in qty_p.columns]
        po_p = mw.pivot(index="FY_Month", columns="FY", values="PO_Count")
        po_p.columns = [f"{c}_PO_Count" for c in po_p.columns]
        mwise = labels.set_index("FY_Month").join(amt_p, how="left").join(qty_p, how="left").join(po_p, how="left")
        if "GRN_Value" in mw.columns:
            grn_p = mw.pivot(index="FY_Month", columns="FY", values="GRN_Value")
            grn_p.columns = [f"{c}_GRN_Value" for c in grn_p.columns]
            mwise = mwise.join(grn_p, how="left")
        mwise = mwise.reset_index().rename(columns={"FY_Month_Label": "Month"})
        a1, a2 = f"{fy1}_Pur_Amount", f"{fy2}_Pur_Amount"
        q1, q2 = f"{fy1}_Pur_Qty", f"{fy2}_Pur_Qty"
        if a1 in mwise.columns and a2 in mwise.columns:
            mwise["Diff_Pur_Amount"] = mwise[a2].fillna(0) - mwise[a1].fillna(0)
            mwise["Pct_Change_Amount_%"] = np.where(
                mwise[a1].fillna(0) != 0,
                (mwise["Diff_Pur_Amount"] / mwise[a1]) * 100,
                np.nan,
            )
        if q1 in mwise.columns and q2 in mwise.columns:
            mwise["Diff_Pur_Qty"] = mwise[q2].fillna(0) - mwise[q1].fillna(0)
            mwise["Pct_Change_Qty_%"] = np.where(
                mwise[q1].fillna(0) != 0,
                (mwise["Diff_Pur_Qty"] / mwise[q1]) * 100,
                np.nan,
            )
        if cons_by_month_fy is not None and not cons_by_month_fy.empty:
            cq = cons_by_month_fy.pivot(index="FY_Month", columns="FY", values="Consumption_Qty")
            cq.columns = [f"{c}_Cons_Qty" for c in cq.columns]
            mwise = mwise.set_index("FY_Month").join(cq, how="left").reset_index()
            cqf1, cqf2 = f"{fy1}_Cons_Qty", f"{fy2}_Cons_Qty"
            if q1 in mwise.columns and cqf1 in mwise.columns:
                mwise["Gap_Pur_vs_Cons_Qty_FY1"] = mwise[q1].fillna(0) - mwise[cqf1].fillna(0)
            if q2 in mwise.columns and cqf2 in mwise.columns:
                mwise["Gap_Pur_vs_Cons_Qty_FY2"] = mwise[q2].fillna(0) - mwise[cqf2].fillna(0)
        mwise.insert(0, "S.No", range(1, len(mwise) + 1))
        sheets["Monthwise FY Comparison"] = mwise
        # Unit × month × FY (long — filter charts / drill-down)
        if "Unit" in df.columns and (df["Unit"].astype(str).str.strip() != "").any():
            udf = df.copy()
            udf["FY_Month"] = udf["Date"].apply(_fy_month_index)
            udf["FY_Month_Label"] = udf["FY_Month"].map(_FY_MONTH_LABELS)
            udf = udf[udf["Unit"].astype(str).str.strip() != ""]
            if not udf.empty:
                mu = udf.groupby(["Unit", "FY", "FY_Month", "FY_Month_Label"]).agg(
                    Purchase_Amount=("Amount", "sum"),
                    Purchase_Qty=("Quantity", "sum"),
                ).reset_index().sort_values(["Unit", "FY_Month", "FY"])
                mu.insert(0, "S.No", range(1, len(mu) + 1))
                sheets["Monthwise Unit Purchase"] = mu

    # 3. Purchase vs Consumption (if consumption available)
    if cons_by_item_fy is not None and not cons_by_item_fy.empty:
        purch = df[df["FY"].isin([fy1, fy2])].groupby(["Item", "FY"]).agg(Purchase_Qty=("Quantity", "sum"), Purchase_Amount=("Amount", "sum")).reset_index()
        pvc = purch.merge(cons_by_item_fy, on=["Item", "FY"], how="outer")
        pvc["Purchase_Qty"] = pvc["Purchase_Qty"].fillna(0)
        pvc["Consumption_Qty"] = pvc["Consumption_Qty"].fillna(0)
        pvc["Gap"] = pvc["Purchase_Qty"] - pvc["Consumption_Qty"]
        pvc["Pattern"] = np.where(pvc["Gap"] > 0, "Stock buildup", np.where(pvc["Gap"] < 0, "Consumption > Purchase", "Balanced"))
        sheets["Purchase vs Consumption"] = pvc

    # 4. Pattern Insights Summary
    pattern_counts = summary["Purchase_Pattern"].value_counts().reset_index()
    pattern_counts.columns = ["Pattern", "Item_Count"]
    sheets["Pattern Insights"] = pattern_counts

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        for sheet_name, sdf in sheets.items():
            safe = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            sdf.to_excel(writer, sheet_name=safe, index=False)
            ws = writer.sheets[safe]
            for i, c in enumerate(sdf.columns):
                try:
                    w = min(40, max(12, sdf[c].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_sensitive_dedup_excel(
    df_raw: pd.DataFrame,
    po_col: str,
    key_cols: list,
    po_amount_col: str = None,
    grn_value_col: str = None,
    unit_col: str = None,
    keep_mode: str = "first",
) -> bytes:
    """
    Remove duplicate lines only when:
      - PO number is same, and
      - at least one selected secondary key matches.
    Rows with blank secondary keys are never auto-dropped.
    """
    if df_raw is None or df_raw.empty:
        return None
    if not po_col or po_col not in df_raw.columns:
        return None
    key_cols = [c for c in (key_cols or []) if c in df_raw.columns and c != po_col]
    if not key_cols:
        return None

    work = df_raw.copy().reset_index(drop=True)
    work["_row_no"] = np.arange(1, len(work) + 1)

    def _norm_text(s: pd.Series) -> pd.Series:
        return (
            s.fillna("")
            .astype(str)
            .str.replace(r"\s+", " ", regex=True)
            .str.strip()
            .str.lower()
            .replace({"nan": "", "none": "", "nat": ""})
        )

    work["_po_norm"] = _norm_text(work[po_col])
    for c in key_cols:
        work[f"_k_{c}"] = _norm_text(work[c])

    sec_cols = [f"_k_{c}" for c in key_cols]
    work["_sec_has_value"] = work[sec_cols].ne("").any(axis=1)
    work["_sec_comp"] = work[sec_cols].agg("||".join, axis=1)
    work["_dedup_key"] = work["_po_norm"] + "||" + work["_sec_comp"]

    valid = (work["_po_norm"] != "") & (work["_sec_has_value"])
    dup_mask = pd.Series(False, index=work.index)
    if valid.any():
        dup_mask_valid = work.loc[valid].duplicated(subset=["_dedup_key"], keep=keep_mode)
        dup_mask.loc[valid] = dup_mask_valid
    work["_is_duplicate_removed"] = dup_mask

    removed = work[work["_is_duplicate_removed"]].copy()
    cleaned = work[~work["_is_duplicate_removed"]].copy()

    po_amount_in_data = po_amount_col if (po_amount_col and po_amount_col in cleaned.columns) else None
    grn_value_in_data = grn_value_col if (grn_value_col and grn_value_col in cleaned.columns) else None
    unit_in_data = unit_col if (unit_col and unit_col in cleaned.columns) else None
    if po_amount_in_data:
        cleaned["_po_amount_num"] = pd.to_numeric(cleaned[po_amount_in_data], errors="coerce").fillna(0)
        cleaned["_po_first_occ"] = ~cleaned.duplicated(subset=["_po_norm"], keep="first")
        cleaned["PO_Amount_Accounted_Once"] = np.where(cleaned["_po_first_occ"], cleaned["_po_amount_num"], 0.0)
        total_po_raw = float(cleaned["_po_amount_num"].sum())
        total_po_once = float(cleaned["PO_Amount_Accounted_Once"].sum())
    else:
        total_po_raw = None
        total_po_once = None

    if grn_value_in_data:
        cleaned["_grn_value_num"] = pd.to_numeric(cleaned[grn_value_in_data], errors="coerce").fillna(0)
        total_grn_value = float(cleaned["_grn_value_num"].sum())
    else:
        total_grn_value = None

    total_po_count = int(cleaned[po_col].astype(str).str.strip().replace({"nan": ""}).loc[lambda s: s != ""].nunique())

    summary_metrics = [
        "Original rows",
        "Rows removed as strict duplicates",
        "Rows kept after cleaning",
        "Unique PO numbers (original)",
        "Unique PO numbers (cleaned)",
        "PO Count (cleaned)",
        "Dedup rule",
    ]
    summary_values = [
        int(len(work)),
        int(len(removed)),
        int(len(cleaned)),
        int(work[po_col].astype(str).nunique()),
        int(cleaned[po_col].astype(str).nunique()),
        total_po_count,
        f"{po_col} + ({', '.join(key_cols)})",
    ]
    if po_amount_in_data:
        summary_metrics.extend(
            [
                f"PO Amount total (raw sum of {po_amount_in_data})",
                "PO Amount total (account once per PO)",
            ]
        )
        summary_values.extend([total_po_raw, total_po_once])
    if total_grn_value is not None:
        summary_metrics.append(f"Total GRN Value ({grn_value_in_data})")
        summary_values.append(total_grn_value)

    summary = pd.DataFrame(
        {
            "Metric": summary_metrics,
            "Value": summary_values,
        }
    )

    removed["_Duplicate_By"] = f"{po_col} + ({', '.join(key_cols)})"
    removed["_Secondary_Key_Normalized"] = removed["_sec_comp"]

    if unit_in_data:
        cleaned["_unit_clean"] = cleaned[unit_in_data].fillna("").astype(str).str.strip()
        unit_view = cleaned.groupby("_unit_clean", as_index=False).agg(
            PO_Count=(po_col, lambda s: s.astype(str).str.strip().replace({"nan": ""}).loc[lambda x: x != ""].nunique()),
            Total_GRN_Value=("_grn_value_num", "sum") if "_grn_value_num" in cleaned.columns else (po_col, lambda _: 0.0),
            Total_PO_Value_Accounted_Once=("PO_Amount_Accounted_Once", "sum") if "PO_Amount_Accounted_Once" in cleaned.columns else (po_col, lambda _: 0.0),
        )
        unit_view = unit_view.rename(columns={"_unit_clean": "Unit"}).sort_values("Total_PO_Value_Accounted_Once", ascending=False)
        if "Total_GRN_Value" in unit_view.columns:
            unit_view["Total_GRN_Value"] = pd.to_numeric(unit_view["Total_GRN_Value"], errors="coerce").fillna(0).round(0)
        if "Total_PO_Value_Accounted_Once" in unit_view.columns:
            unit_view["Total_PO_Value_Accounted_Once"] = pd.to_numeric(unit_view["Total_PO_Value_Accounted_Once"], errors="coerce").fillna(0).round(0)
    else:
        unit_view = pd.DataFrame({"Note": ["Map Unit column to get unit-wise bifurcation."]})

    drop_cols = [c for c in work.columns if c.startswith("_k_")] + ["_po_norm", "_sec_has_value", "_sec_comp", "_dedup_key"]
    cleaned_out = cleaned.drop(
        columns=[c for c in drop_cols + ["_is_duplicate_removed", "_po_amount_num", "_po_first_occ", "_grn_value_num", "_unit_clean"] if c in cleaned.columns],
        errors="ignore",
    )
    removed_out = removed.drop(columns=[c for c in drop_cols if c in removed.columns], errors="ignore")

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        unit_view.to_excel(writer, sheet_name="Unit_Wise_Bifurcation", index=False)
        cleaned_out.to_excel(writer, sheet_name="Cleaned_Data", index=False)
        removed_out.to_excel(writer, sheet_name="Removed_Duplicates", index=False)
        for sheet_name, sdf in {
            "Summary": summary,
            "Unit_Wise_Bifurcation": unit_view,
            "Cleaned_Data": cleaned_out,
            "Removed_Duplicates": removed_out,
        }.items():
            ws = writer.sheets[sheet_name]
            for i, c in enumerate(sdf.columns):
                try:
                    w = min(45, max(12, sdf[c].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


def build_branding_event_analytics_excel(
    df_raw: pd.DataFrame,
    date_col: str,
    event_col: str,
    amount_col: str,
    category_col: str = None,
    subcategory_col: str = None,
    unit_col: str = None,
    po_col: str = None,
) -> bytes:
    """Dedicated Branding/Event analytics workbook. Uses one row per PO per Event so PO amount & PO count are not duplicated."""
    if df_raw is None or df_raw.empty:
        return None
    if not date_col or date_col not in df_raw.columns:
        return None
    if not event_col or event_col not in df_raw.columns:
        return None
    if not amount_col or amount_col not in df_raw.columns:
        return None
    if not po_col or po_col not in df_raw.columns:
        return None

    df = df_raw.copy()
    df["Date"] = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
    df["YearMonth"] = df["Date"].dt.to_period("M").astype(str)
    df["Event_Name"] = df[event_col].fillna("").astype(str).str.strip()
    df["Amount"] = pd.to_numeric(df[amount_col], errors="coerce").fillna(0)
    df["Category"] = df[category_col].fillna("").astype(str).str.strip() if category_col and category_col in df.columns else ""
    df["Subcategory"] = df[subcategory_col].fillna("").astype(str).str.strip() if subcategory_col and subcategory_col in df.columns else ""
    df["Unit"] = df[unit_col].fillna("").astype(str).str.strip() if unit_col and unit_col in df.columns else ""
    df["PO_Number"] = df[po_col].astype(str).str.strip()
    df = df[(df["Event_Name"] != "") & (df["PO_Number"] != "")].copy()
    if df.empty:
        return None

    # One row per PO + Event: amount counted once per PO (same value on each GRN line → take first)
    df_work = df.groupby(["PO_Number", "Event_Name"], as_index=False, sort=False).agg(
        Amount=("Amount", "first"),
        YearMonth=("YearMonth", "first"),
        Category=("Category", "first"),
        Subcategory=("Subcategory", "first"),
        Unit=("Unit", "first"),
    )

    # 1) Category + Unit + Subcategory
    if (df_work["Category"] != "").any() or (df_work["Subcategory"] != "").any() or (df_work["Unit"] != "").any():
        cus = df_work.groupby(["Category", "Subcategory", "Unit"], as_index=False).agg(
            PO_Amount=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
            Event_Name_Count=("Event_Name", "nunique"),
        ).sort_values("PO_Amount", ascending=False)
        cus.insert(0, "S.No", range(1, len(cus) + 1))
    else:
        cus = pd.DataFrame({"Note": ["Map Category/Subcategory/Unit for category-unit-subcategory analysis."]})

    # 2) Event names — PO amount (once per PO) and PO count (distinct POs per event)
    event_collective = df_work.groupby("Event_Name", as_index=False).agg(
        PO_Amount=("Amount", "sum"),
        PO_Count=("PO_Number", "count"),
        Unit_Count=("Unit", lambda s: s[s.astype(str).str.strip() != ""].nunique()),
        Month_Count=("YearMonth", lambda s: s[s.astype(str).str.strip() != ""].nunique()),
    ).sort_values("PO_Amount", ascending=False)
    event_collective.insert(0, "S.No", range(1, len(event_collective) + 1))

    # 3) Unit wise
    if (df_work["Unit"] != "").any():
        unit_wise = df_work[df_work["Unit"] != ""].groupby("Unit", as_index=False).agg(
            PO_Amount=("Amount", "sum"),
            PO_Count=("PO_Number", "nunique"),
            Event_Count=("Event_Name", "nunique"),
        ).sort_values("PO_Amount", ascending=False)
        unit_wise.insert(0, "S.No", range(1, len(unit_wise) + 1))
    else:
        unit_wise = pd.DataFrame({"Note": ["Map Unit column for unit-wise event expenditure."]})

    # 4) Event wise by unit (matrix) — PO-level amounts
    if (df_work["Unit"] != "").any():
        evu = pd.pivot_table(
            df_work[df_work["Unit"] != ""],
            values="Amount",
            index="Event_Name",
            columns="Unit",
            aggfunc="sum",
            fill_value=0,
            margins=True,
            margins_name="Total",
        ).reset_index()
    else:
        evu = pd.DataFrame({"Note": ["Map Unit column for event-wise by unit matrix."]})

    # 5) Month wise
    month_wise = df_work[df_work["YearMonth"].astype(str).str.strip() != ""].groupby("YearMonth", as_index=False).agg(
        PO_Amount=("Amount", "sum"),
        PO_Count=("PO_Number", "nunique"),
        Event_Count=("Event_Name", "nunique"),
    ).sort_values("YearMonth")
    month_wise.insert(0, "S.No", range(1, len(month_wise) + 1))

    sheets = {
        "Category_Unit_Subcategory": cus,
        "Event_Collective_Expenditure": event_collective,
        "Event_Wise_Unit_Wise": evu,
        "Unit_Wise": unit_wise,
        "Month_Wise": month_wise,
    }
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        for sheet_name, sdf in sheets.items():
            safe = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
            sdf.to_excel(writer, sheet_name=safe, index=False)
            ws = writer.sheets[safe]
            for i, c in enumerate(sdf.columns):
                try:
                    w = min(45, max(12, sdf[c].astype(str).str.len().max() + 2))
                except Exception:
                    w = 15
                ws.set_column(i, i, w)
    buffer.seek(0)
    return buffer.getvalue()


col_map = {
    "date": date_col,
    "item": item_col,
    "product_code": product_code_col if product_code_col != "(optional)" else None,
    "vendor": vendor_col,
    "unit": unit_col if unit_col != "(optional)" else None,
    "po_wo": po_wo_col if po_wo_col != "(optional)" else None,
    "invoice_date": invoice_date_col if invoice_date_col != "(optional)" else None,
    "qty": qty_col,
    "grn_value": grn_value_col,
    "grn_no": grn_no_col if grn_no_col != "(optional)" else None,
    "po_amount": po_amount_col if po_amount_col != "(optional)" else None,
    "category": category_col if category_col != "(optional)" else None,
    "subcategory": subcategory_col if subcategory_col != "(optional)" else None,
    "category_rename": category_rename.strip() if category_rename else None,
    "central_purchase_keywords": central_purchase_keywords.strip() if central_purchase_keywords else None,
    "central_buying_unit": central_buying_unit.strip() or None,
    "central_cons_store_to_unit": central_cons_store_to_unit.strip() or None,
    "po": po_col,
    "rate": rate_col if rate_col != "(optional)" else None,
    "contract": contract_col if contract_col != "(optional)" else None,
}

# ---------- SENSITIVE DUPLICATE CLEANER ----------
with st.expander("🧹 Sensitive Duplicate PO Cleaner", expanded=False):
    st.markdown(
        "Remove duplicates **carefully**: a row is removed only when **PO Number matches** and your selected secondary key(s) "
        "(Item / Product Code / Product Description) also match after text normalization."
    )
    st.caption("Multi-line POs with different items/descriptions are kept. PO Amount is also provided as account-once-per-PO to avoid repeated totals.")

    def _default_idx(opts, val):
        if val in opts:
            return opts.index(val)
        return 0

    dup_po_col = st.selectbox(
        "PO Number column",
        options=[""] + columns,
        index=_default_idx([""] + columns, po_col),
        key="dup_po_col",
        format_func=lambda x: "(not selected)" if x == "" else x,
    )

    secondary_candidates = [c for c in [item_col, product_code_col, "Product Description", "Description", "Item Description"] if c and c in columns]
    secondary_candidates = list(dict.fromkeys(secondary_candidates))
    secondary_cols = st.multiselect(
        "Secondary matching columns (select at least one)",
        options=columns,
        default=[c for c in secondary_candidates if c in columns],
        key="dup_secondary_cols",
        help="Duplicates are removed only when PO Number + selected secondary values are the same.",
    )

    keep_choice = st.radio(
        "If exact duplicate rows are found, keep which one?",
        options=["First occurrence", "Last occurrence"],
        horizontal=True,
        key="dup_keep_choice",
    )

    if st.button("Generate Sensitive Deduplicated Excel", type="primary", key="gen_sensitive_dedup"):
        if not dup_po_col:
            st.warning("Select PO Number column first.")
        elif not secondary_cols:
            st.warning("Select at least one secondary matching column.")
        else:
            keep_mode = "first" if keep_choice == "First occurrence" else "last"
            with st.spinner("Building sensitive deduplicated file..."):
                dedup_buf = build_sensitive_dedup_excel(
                    df_raw=df_raw,
                    po_col=dup_po_col,
                    key_cols=secondary_cols,
                    po_amount_col=po_amount_col if po_amount_col != "(optional)" else None,
                    grn_value_col=grn_value_col,
                    unit_col=unit_col if unit_col != "(optional)" else None,
                    keep_mode=keep_mode,
                )
            if dedup_buf:
                st.session_state.report_buffer_sensitive_dedup = dedup_buf
                st.success("Sensitive deduplicated file is ready. Download below.")
                st.rerun()
            else:
                st.warning("Could not generate file. Check PO column and secondary key mapping.")

    if st.session_state.report_buffer_sensitive_dedup is not None:
        st.download_button(
            label="Download Sensitive Deduplicated Excel",
            data=st.session_state.report_buffer_sensitive_dedup,
            file_name="sensitive_po_deduplicated.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            key="dl_sensitive_dedup",
        )

# ---------- GRN DETAILS (uses main purchase file) ----------
with st.expander("🧾 GRN duplicate-free & FY workbook — from main purchase file", expanded=False):
    st.markdown(
        "Uses the **main purchase upload** and its column mapping. Output: **de-duplicated GRN values**, "
        "**India FY (Apr–Mar)**, **Unit / Category / Item / Subcategory**, **PO vs GRN pending** and **gap by FY**."
    )
    st.caption(
        "For a **separate GRN-only Excel file**, use the expander **📦 GRN-only Excel** at the **top** of the page (no main file required)."
    )
    st.caption("Map **PO Amount**, **GRN number**, **Product code**, **Subcategory** when available.")
    if st.button("Generate GRN duplicate-free & FY Excel", type="primary", key="gen_grn_details"):
        with st.spinner("Building GRN details workbook..."):
            cancel_df = cancelled_raw if (cancelled_raw is not None and cancelled_col_map) else None
            grn_buf = build_grn_details_excel(
                df_raw=df_raw,
                col_map=col_map,
                cancelled_df=cancel_df,
                cancelled_col_map=cancelled_col_map,
            )
        if grn_buf:
            st.session_state.report_buffer_grn_details = grn_buf
            st.success("GRN duplicate-free / FY workbook ready. Download below.")
            st.rerun()
        else:
            st.warning(
                "Could not build GRN workbook. Ensure Date, Item, PO Number and GRN Value are mapped and have valid rows."
            )
    if st.session_state.report_buffer_grn_details is not None:
        st.download_button(
            label="Download GRN duplicate-free & FY Excel",
            data=st.session_state.report_buffer_grn_details,
            file_name="grn_duplicate_free_fy_workbook.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            key="dl_grn_details",
        )

# ---------- PURCHASE (GRN) VS CONSUMPTION EXCEL (main upload + consumption upload) ----------
with st.expander("🎯 Branding / Event Analytics — separate workbook", expanded=False):
    st.markdown(
        "Build a separate workbook for branding/event spend with: **Category-Unit-Subcategory**, "
        "**Event collective expenditure** (with **PO_Amount** and **PO_Count** per event — each PO counted **once**), "
        "**Event-wise Unit-wise**, **Unit-wise**, and **Month-wise**."
    )
    st.caption(
        "Map **PO Number** and use **PO Amount** as the expenditure column when possible. "
        "Multiple GRN lines for the same PO are collapsed so the PO amount is not double-counted."
    )
    event_name_col = st.selectbox(
        "Event Name column",
        options=[""] + columns,
        key="brand_event_name_col",
        format_func=lambda x: "(not selected)" if x == "" else x,
    )
    _brand_po_idx = 0
    if po_col and po_col in columns:
        try:
            _brand_po_idx = ([""] + columns).index(po_col)
        except ValueError:
            _brand_po_idx = 0
    brand_po_col = st.selectbox(
        "PO Number column (required — one PO amount & one PO count per event)",
        options=[""] + columns,
        index=_brand_po_idx,
        key="brand_po_col",
        format_func=lambda x: "(not selected)" if x == "" else x,
    )
    amount_source_opts = []
    if po_amount_col != "(optional)":
        amount_source_opts.append(po_amount_col)
    if grn_value_col:
        amount_source_opts.append(grn_value_col)
    amount_source_opts = list(dict.fromkeys([c for c in amount_source_opts if c and c in columns]))
    default_amount = amount_source_opts[0] if amount_source_opts else ""
    brand_amount_col = st.selectbox(
        "Expenditure amount column",
        options=[""] + columns,
        index=([""] + columns).index(default_amount) if default_amount in columns else 0,
        key="brand_amount_col",
        format_func=lambda x: "(not selected)" if x == "" else x,
        help="Prefer PO Amount for committed spend or GRN Value for received spend.",
    )
    if st.button("Generate Branding/Event Analytics Excel", type="primary", key="gen_brand_event"):
        if not event_name_col:
            st.warning("Select Event Name column.")
        elif not brand_po_col:
            st.warning("Select PO Number column so PO amount and PO count are not duplicated across GRN lines.")
        elif not brand_amount_col:
            st.warning("Select Expenditure amount column (prefer PO Amount).")
        else:
            with st.spinner("Building Branding/Event analytics workbook..."):
                be_buf = build_branding_event_analytics_excel(
                    df_raw=df_raw,
                    date_col=date_col,
                    event_col=event_name_col,
                    amount_col=brand_amount_col,
                    category_col=category_col if category_col != "(optional)" else None,
                    subcategory_col=subcategory_col if subcategory_col != "(optional)" else None,
                    unit_col=unit_col if unit_col != "(optional)" else None,
                    po_col=brand_po_col,
                )
            if be_buf:
                st.session_state.report_buffer_branding_event = be_buf
                st.success("Branding/Event workbook ready. Download below.")
                st.rerun()
            else:
                st.warning(
                    "Could not build workbook. Ensure Date, Event Name, PO Number, and Amount columns are valid "
                    "and rows have both event and PO filled."
                )
    if st.session_state.report_buffer_branding_event is not None:
        st.download_button(
            label="Download Branding/Event Analytics Excel",
            data=st.session_state.report_buffer_branding_event,
            file_name="branding_event_analytics.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            key="dl_brand_event",
        )

# ---------- PURCHASE (GRN) VS CONSUMPTION EXCEL (main upload + consumption upload) ----------
with st.expander("📊 Purchase (GRN) vs Consumption — comparison Excel", expanded=False):
    st.markdown(
        "Compare **GRN-level purchase** (quantity & value from the main file) with **consumption** from the consumption file. "
        "Includes: Summary, Item, Unit, Category, Item×Unit detail, and Department (from consumption if mapped). "
        "Items align by **same name** (case-insensitive). Use **Store→Unit** when store labels differ from purchase Unit codes."
    )
    if consumption_raw is None or not consumption_columns:
        st.caption("Upload a consumption file at the top and map Store, Item, Quantity in the consumption expander.")
    elif not consumption_col_map:
        st.caption("Select Store, Item, and Quantity in the consumption mapping expander above.")
    else:
        pvc_dept = st.selectbox(
            "Department column (optional, consumption only)",
            options=["(skip)"] + consumption_columns,
            key="pvc_dept",
            format_func=lambda x: "(skip)" if x == "(skip)" else x,
        )
        pvc_unit_map = st.text_input(
            "Store → Unit mapping (optional)",
            value="HitechCity=HTC, Secunderabad=SEC, Malakpet=MLK, Somajiguda=SMJ",
            key="pvc_unit_map",
            help="When consumption Store names differ from purchase Unit codes. Format: StoreName=HTC, ...",
        )
        if st.button("Generate Purchase vs Consumption Excel", type="primary", key="gen_pvc"):
            cons_map = {**consumption_col_map}
            cons_map["department"] = None if pvc_dept == "(skip)" else pvc_dept
            cons_map["unit_mapping"] = pvc_unit_map.strip() or None
            cancel_df = cancelled_raw if (cancelled_raw is not None and cancelled_col_map) else None
            with st.spinner("Building Purchase vs Consumption Excel..."):
                buf_pvc = build_purchase_vs_consumption_excel(
                    df_raw,
                    col_map,
                    consumption_raw,
                    cons_map,
                    item_category_map=item_category_map,
                    cancelled_df=cancel_df,
                    cancelled_col_map=cancelled_col_map,
                )
            if buf_pvc:
                st.session_state.report_buffer_pvc = buf_pvc
                st.success("Purchase vs Consumption Excel ready. Download below.")
                st.rerun()
            else:
                st.warning(
                    "Could not build the file. Ensure the main file has valid Date/Item/PO/Qty/GRN Value rows, "
                    "and consumption has Store, Item, and Quantity with data."
                )
        if st.session_state.report_buffer_pvc is not None:
            st.download_button(
                label="Download Purchase vs Consumption Excel",
                data=st.session_state.report_buffer_pvc,
                file_name="purchase_grn_vs_consumption.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key="dl_pvc",
            )

# ---------- FY COMPARISON (two file uploads) — visible before/without main report ----------
with st.expander("📅 FY Comparison — Upload two FY files to compare", expanded=True):
    st.markdown("**Upload two separate purchase files** (one per fiscal year) to compare items, purchase frequency, and consumption patterns.")
    st.caption(
        "The FY Excel includes **Monthwise FY Comparison**: Apr–Mar aligned rows (same fiscal month in each year), "
        "with purchase amount/qty/PO count per FY, year-on-year diff & % change, optional consumption by month, and **Monthwise Unit Purchase** when Unit is mapped."
    )
    fy1_file = st.file_uploader("Upload FY1 purchase data (e.g. FY23-24)", type=["xlsx", "xls", "csv"], key="fy1_file", help="First fiscal year purchase data")
    fy2_file = st.file_uploader("Upload FY2 purchase data (e.g. FY24-25)", type=["xlsx", "xls", "csv"], key="fy2_file", help="Second fiscal year purchase data")
    fy1_raw, fy2_raw = None, None
    if fy1_file:
        fy1_raw, e1 = load_data(fy1_file)
        if e1:
            st.warning(f"FY1 file: {e1}")
    if fy2_file:
        fy2_raw, e2 = load_data(fy2_file)
        if e2:
            st.warning(f"FY2 file: {e2}")
    use_two_uploads = fy1_raw is not None and not fy1_raw.empty and fy2_raw is not None and not fy2_raw.empty
    if use_two_uploads:
        st.success("Both FY files uploaded. Map columns below (same structure for both files).")
        fy_cols = list(fy1_raw.columns)
        st.markdown("**Map FY file columns** (applies to both FY1 & FY2)")
        fy_date = st.selectbox("Date column", options=[""] + fy_cols, key="fy_date", format_func=lambda x: "(not selected)" if x == "" else x)
        fy_item = st.selectbox("Item column", options=[""] + fy_cols, key="fy_item", format_func=lambda x: "(not selected)" if x == "" else x)
        fy_vendor = st.selectbox("Vendor column", options=[""] + fy_cols, key="fy_vendor", format_func=lambda x: "(not selected)" if x == "" else x)
        fy_qty = st.selectbox("Quantity column", options=[""] + fy_cols, key="fy_qty", format_func=lambda x: "(not selected)" if x == "" else x)
        fy_grn = st.selectbox("GRN Value column", options=[""] + fy_cols, key="fy_grn", format_func=lambda x: "(not selected)" if x == "" else x)
        fy_po = st.selectbox("PO Number column", options=[""] + fy_cols, key="fy_po", format_func=lambda x: "(not selected)" if x == "" else x)
        fy_unit = st.selectbox("Unit (optional)", options=["(optional)"] + fy_cols, key="fy_unit", format_func=lambda x: "(skip)" if x == "(optional)" else x)
        fy_cat = st.selectbox("Category (optional)", options=["(optional)"] + fy_cols, key="fy_cat", format_func=lambda x: "(skip)" if x == "(optional)" else x)
        fy_po_amt = st.selectbox("PO Amount (optional)", options=["(optional)"] + fy_cols, key="fy_po_amt", format_func=lambda x: "(skip)" if x == "(optional)" else x)
        fy1_label = st.text_input("FY1 label (e.g. FY23-24)", value="FY23-24", key="fy1_label")
        fy2_label = st.text_input("FY2 label (e.g. FY24-25)", value="FY24-25", key="fy2_label")
        if fy_date and fy_item and fy_vendor and fy_qty and fy_grn and fy_po:
            fy_col_map = {
                "date": fy_date, "item": fy_item, "vendor": fy_vendor, "qty": fy_qty,
                "grn_value": fy_grn, "po": fy_po,
                "unit": fy_unit if fy_unit != "(optional)" else None,
                "category": fy_cat if fy_cat != "(optional)" else None,
                "po_amount": fy_po_amt if fy_po_amt != "(optional)" else None,
            }
            if st.button("Generate FY Comparison Excel", type="primary", key="gen_fy_comp"):
                with st.spinner("Building FY comparison report..."):
                    buf_fy = build_fy_comparison_excel(
                        df_fy1_raw=fy1_raw, df_fy2_raw=fy2_raw, col_map=fy_col_map,
                        fy1=fy1_label, fy2=fy2_label,
                        consumption_raw=consumption_raw if (consumption_raw is not None and consumption_col_map) else None,
                        consumption_col_map=consumption_col_map,
                    )
                if buf_fy:
                    st.session_state.report_buffer_fy_comparison = buf_fy
                    st.success("FY Comparison Excel ready. Download below.")
                    st.rerun()
                else:
                    st.warning("Could not build FY comparison. Check column mapping and ensure both files have valid data.")
        if st.session_state.report_buffer_fy_comparison is not None:
            st.download_button(
                label="Download FY Comparison Excel",
                data=st.session_state.report_buffer_fy_comparison,
                file_name="fy_comparison_purchase_consumption.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key="dl_fy_comp",
            )
    else:
        st.caption("Upload both FY1 and FY2 files above to enable FY comparison.")

if st.button("Generate Report", type="primary", use_container_width=True):
    use_sum = "Sum" in amount_per_po
    pt_df = patient_raw if (patient_raw is not None and patient_col_map) else None
    cancel_df = cancelled_raw if (cancelled_raw is not None and cancelled_col_map) else None
    with st.spinner("Building analytics..."):
        cons_for_main = consumption_raw if (consumption_raw is not None and consumption_col_map) else None
        _grn_u_df, _grn_u_map = grn_upload_params_for_main_report()
        result = process_and_analyze(
            df_raw,
            col_map,
            high_value,
            use_sum_amount=use_sum,
            patient_df=pt_df,
            patient_col_map=patient_col_map,
            cancelled_df=cancel_df,
            cancelled_col_map=cancelled_col_map,
            item_category_map=item_category_map,
            item_category_apply_mode=item_category_apply_mode,
            consumption_raw=cons_for_main,
            consumption_col_map=consumption_col_map,
            grn_upload_df=_grn_u_df,
            grn_upload_col_map=_grn_u_map,
        )

    if isinstance(result, dict) and result.get("error"):
        st.error(result["error"])
    else:
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
            for sheet_name, df in result.items():
                safe_name = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
                if sheet_name == "Master Summary":
                    df.to_excel(writer, sheet_name=safe_name, index=False)
                    ws = writer.sheets[safe_name]
                    _apply_master_summary_excel_format(writer, ws, df)
                else:
                    df.to_excel(writer, sheet_name=safe_name, index=True)
                    ws = writer.sheets[safe_name]
                    for i, col in enumerate(df.reset_index().columns):
                        try:
                            w = min(40, max(12, df.reset_index()[col].astype(str).str.len().max() + 2))
                        except Exception:
                            w = 15
                        ws.set_column(i, i, w)
                if sheet_name == "Cat vs Branch Compare" and isinstance(df, pd.DataFrame) and not df.empty:
                    if "Highest_Unit" in df.columns:
                        _apply_cat_branch_compare_highlights(writer, ws, df)

        buffer.seek(0)
        st.session_state.report_buffer = buffer.getvalue()
        _po_agg = result.get("PO_Summary_One_Row_Per_PO")
        if _po_agg is None or _po_agg.empty:
            _po_agg = result["Raw_Data_PO_Deduped"]
        st.session_state.po_deduped = _po_agg.copy()

        # Build second Excel: Category Unit Detailed (why orders high, top 10 items, Furniture World, patient analysis)
        pt_df = patient_raw if (patient_raw is not None and patient_col_map) else None
        cat_unit_report = build_category_unit_detailed_report(_po_agg, col_map,
                                                             patient_df=pt_df, patient_col_map=patient_col_map)
        # Add Deep Impact Analytics (Power BI / Tableau style: why HTC consumes more despite fewer patients)
        deep_impact = build_deep_impact_analytics(_po_agg, col_map,
                                                 patient_df=pt_df, patient_col_map=patient_col_map)
        chart_data = deep_impact.pop("_chart_data", None)
        st.session_state.deep_impact_chart_data = chart_data
        pt_summ = chart_data.get("pt_summary") if chart_data else None
        pt_verif = chart_data.get("patient_verification") if chart_data else None
        pt_direct_indirect_verif = chart_data.get("patient_direct_indirect_verif") if chart_data else None
        pt_spend_by_cat = chart_data.get("patient_spend_by_cat") if chart_data else None
        if deep_impact:
            for k, v in deep_impact.items():
                if isinstance(v, pd.DataFrame):
                    cat_unit_report[k] = v
        if cat_unit_report:
            buf2 = io.BytesIO()
            with pd.ExcelWriter(buf2, engine="xlsxwriter") as writer:
                used_sheet_names = set()  # case-insensitive dedup (Excel treats "Linen" == "linen")
                for sheet_name, df in cat_unit_report.items():
                    if sheet_name.startswith("_"):
                        continue
                    safe_name = re.sub(r'[\\/*?:\[\]]', '', sheet_name)[:31]
                    base_name = safe_name
                    idx = 1
                    while safe_name.lower() in used_sheet_names:
                        safe_name = (base_name[:28] + f"_{idx}")[:31]
                        idx += 1
                    used_sheet_names.add(safe_name.lower())
                    df.to_excel(writer, sheet_name=safe_name, index=False)
                    ws = writer.sheets[safe_name]
                    for i, col in enumerate(df.columns):
                        try:
                            w = min(40, max(12, df[col].astype(str).str.len().max() + 2))
                        except Exception:
                            w = 15
                        ws.set_column(i, i, w)
            buf2.seek(0)
            st.session_state.report_buffer_cat_unit = buf2.getvalue()
        else:
            st.session_state.report_buffer_cat_unit = None

        _main_names = [k for k in result.keys() if k and not str(k).startswith("_")]
        _cat_names = (
            [k for k in cat_unit_report.keys() if k and not str(k).startswith("_")]
            if cat_unit_report else []
        )
        st.session_state.report_workbook_meta = {
            "main_sheet_count": len(_main_names),
            "main_sheet_names": _main_names,
            "cat_unit_sheet_count": len(_cat_names),
            "cat_unit_sheet_names": _cat_names[:60],
        }

        rd = _po_agg
        total_grn = rd["GRN_Value"].sum()
        tot_po_val = float(rd["Amount"].sum())
        LAKH = 1e5
        gap_amt = tot_po_val - float(total_grn)
        gap_pct = (gap_amt / tot_po_val * 100.0) if tot_po_val > 0 else 0.0
        period_str = ""
        if "Date" in rd.columns:
            dts = pd.to_datetime(rd["Date"], errors="coerce").dropna()
            if len(dts):
                period_str = f"{dts.min().strftime('%d-%b-%Y')} → {dts.max().strftime('%d-%b-%Y')}"
        cat_top5 = None
        if "Category" in rd.columns:
            cg = rd[rd["Category"].astype(str).str.strip() != ""]
            if not cg.empty:
                cat_top5 = cg.groupby("Category")["Amount"].sum().reset_index()
                cat_top5.columns = ["Category", "Amount"]
                cat_top5["Amount_lakhs"] = (cat_top5["Amount"] / LAKH).round(0)
                cat_top5 = cat_top5.sort_values("Amount", ascending=False).head(5)
        if "Category" in rd.columns:
            cu = rd["Category"].astype(str).str.upper()
            maint_l = float(rd[cu.str.contains("MAINT|AMC", na=False)]["Amount"].sum()) / LAKH
            sub_l = float(rd[cu.str.contains("SUBSCRIPTION|RENEWAL", na=False)]["Amount"].sum()) / LAKH
        else:
            maint_l = 0.0
            sub_l = 0.0
        central_l = None
        if "Is_Central" in rd.columns:
            cen = rd[rd["Is_Central"] == True]  # noqa: E712
            if not cen.empty:
                central_l = float(cen["Amount"].sum()) / LAKH
        n_units = 0
        if "Unit" in rd.columns:
            n_units = int(rd[rd["Unit"].astype(str).str.strip() != ""]["Unit"].nunique())
        top_unit_name, top_unit_lakhs = None, None
        if "Unit" in rd.columns:
            uu = rd[rd["Unit"].astype(str).str.strip() != ""].groupby("Unit")["Amount"].sum().sort_values(ascending=False)
            if len(uu) > 0:
                top_unit_name = str(uu.index[0])
                top_unit_lakhs = float(uu.iloc[0]) / LAKH
        unit_wise = result.get("Unit_Wise")
        reg_df = result.get("Regularisation POs WOs")
        reg_month_wise = reg_df[["Month", "Regularised PO Count"]] if isinstance(reg_df, pd.DataFrame) and "Regularised PO Count" in reg_df.columns and "Month" in reg_df.columns else None
        insights_df = result.get("Insights")
        unit_reg_rank = result.get("Unit_Reg_Rank")
        _mw = result.get("Monthly_PO_Summary") if isinstance(result, dict) else None
        if _mw is None or not isinstance(_mw, pd.DataFrame) or _mw.empty:
            _mw = result.get("Month_Wise") if isinstance(result, dict) else None
        st.session_state.report_summary = {
            "total": float(_mw["Total_Amount"].sum()) if _mw is not None and "Total_Amount" in _mw.columns else 0.0,
            "total_grn": total_grn,
            "total_po_val": tot_po_val,
            "gap_pct": gap_pct,
            "gap_amt": gap_amt,
            "period_str": period_str,
            "months": int(_mw["YearMonth"].nunique()) if _mw is not None and "YearMonth" in _mw.columns else 0,
            "items": result["Item_Wise"].shape[0],
            "vendors": result["Vendor_Wise"].shape[0],
            "hv_count": result["High_Value"].shape[0],
            "po_count": rd["PO_Number"].nunique(),
            "unit_wise": unit_wise,
            "reg_month_wise": reg_month_wise,
            "insights": insights_df,
            "unit_reg_rank": unit_reg_rank,
            "patient_summary": pt_summ,
            "patient_verification": pt_verif,
            "patient_direct_indirect_verif": pt_direct_indirect_verif,
            "patient_spend_by_cat": pt_spend_by_cat,
            "cat_top5": cat_top5,
            "maint_lakhs": maint_l,
            "sub_lakhs": sub_l,
            "central_lakhs": central_l,
            "n_units": n_units,
            "top_unit_name": top_unit_name,
            "top_unit_lakhs": top_unit_lakhs,
            "exec_alerts": result.get("Executive_Management_Alerts"),
            "exec_trend": result.get("Monthly_Procurement_Trend"),
        }

# Show download and summary whenever we have a report (persists across reruns)
if st.session_state.report_buffer is not None:
    st.success("Report generated. Review the **Purchase head** snapshot below, then download workbooks.")

    if st.session_state.report_summary:
        s = st.session_state.report_summary
        st.markdown(
            """
<div style="background: linear-gradient(135deg, #0f172a 0%, #1d4ed8 48%, #1e3a8a 100%); color: white; padding: 22px 24px;
  border-radius: 14px; margin-bottom: 8px; box-shadow: 0 4px 18px rgba(29,78,216,0.38);">
  <div style="font-size: 0.82rem; opacity: 0.9; letter-spacing: 0.1em; text-transform: uppercase;">Executive dashboard</div>
  <div style="font-size: 1.65rem; font-weight: 700; margin-top: 4px;">Purchase head review</div>
  <div style="font-size: 0.95rem; opacity: 0.92; margin-top: 8px; line-height: 1.45;">
    PO-level totals (each PO counted once). Master Summary sheet in the Excel file mirrors KPIs and drill-down tables.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )
        if s.get("period_str"):
            st.markdown(f"**Reporting period:** {s['period_str']}")
        _meta_wb = st.session_state.get("report_workbook_meta")
        if isinstance(_meta_wb, dict) and _meta_wb:
            with st.expander("Workbook overview — sheets included in downloads", expanded=False):
                st.markdown(
                    f"**Main report:** {_meta_wb.get('main_sheet_count', 0)} sheets — "
                    f"Master Summary, **Executive Management Alerts**, **Monthly Procurement Trend**, **Vendor Pareto**, "
                    f"**Unit vs Patient Benchmark**, **Per-Patient Direct/Indirect** (when mapped), Monthly/Unit PO views, categories, GRN tabs, patient tabs, etc."
                )
                _mn = _meta_wb.get("main_sheet_names") or []
                if _mn:
                    st.caption("Main Excel sheet names (scroll in Excel for full list):")
                    st.code("\n".join(str(x) for x in _mn[:45]) + ("\n…" if len(_mn) > 45 else ""), language=None)
                st.markdown(
                    f"**Category & Unit detailed:** {_meta_wb.get('cat_unit_sheet_count', 0)} sheets "
                    "(deep impact, patient footfall, top items, etc.)."
                )
                _cn = _meta_wb.get("cat_unit_sheet_names") or []
                if _cn:
                    st.code("\n".join(str(x) for x in _cn[:40]) + ("\n…" if len(_cn) > 40 else ""), language=None)
        tot_pv = float(s.get("total_po_val", s["total"]))
        tot_gv = float(s.get("total_grn", 0))
        gap_pct = float(s.get("gap_pct", 0))
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total PO value (committed)", f"₹ {tot_pv:,.0f}", delta=f"{tot_pv / 1e5:,.0f} lakhs", delta_color="off")
        m2.metric("Total GRN value (received)", f"₹ {tot_gv:,.0f}", delta=f"{tot_gv / 1e5:,.0f} lakhs", delta_color="off")
        m3.metric("PO vs GRN gap", f"{gap_pct:.0f}%", delta=f"₹ {float(s.get('gap_amt', tot_pv - tot_gv)):,.0f}", delta_color="inverse")
        m4.metric("Active months", f"{int(s['months'])}")
        m5, m6, m7, m8, m9 = st.columns(5)
        m5.metric("Unique POs", f"{int(s['po_count']):,}")
        m6.metric("SKU / items", f"{int(s['items']):,}")
        m7.metric("Vendors", f"{int(s['vendors']):,}")
        m8.metric("High-value POs", f"{int(s['hv_count']):,}")
        m9.metric("Branches / units", f"{int(s.get('n_units', 0))}")
        st.markdown("##### Spend signals (category rules)")
        s1, s2, s3, s4 = st.columns(4)
        tu = s.get("top_unit_name")
        tl = s.get("top_unit_lakhs")
        s1.metric("Top unit by PO value", tu or "—", delta=f"{tl:,.0f} lakhs" if tl is not None else None, delta_color="off")
        s2.metric("Maint. & AMC (est.)", f"{float(s.get('maint_lakhs', 0)):,.0f} lakhs")
        s3.metric("Subscription & renewals (est.)", f"{float(s.get('sub_lakhs', 0)):,.0f} lakhs")
        cl = s.get("central_lakhs")
        s4.metric("Central / hub (tagged)", f"{cl:,.0f} lakhs" if cl is not None else "—")
        ct5 = s.get("cat_top5")
        if ct5 is not None and isinstance(ct5, pd.DataFrame) and not ct5.empty:
            st.markdown("##### Top spend categories")
            cleft, cright = st.columns((1, 1))
            with cleft:
                disp = ct5[["Category", "Amount_lakhs"]].copy()
                disp.columns = ["Category", "Amount (lakhs)"]
                st.dataframe(disp, use_container_width=True, hide_index=True)
            with cright:
                if HAS_PLOTLY:
                    fig_c = px.bar(
                        ct5.head(8),
                        x="Amount_lakhs",
                        y="Category",
                        orientation="h",
                        color="Amount_lakhs",
                        color_continuous_scale="Blues",
                        labels={"Amount_lakhs": "Lakhs", "Category": ""},
                    )
                    fig_c.update_layout(showlegend=False, yaxis={"categoryorder": "total ascending"}, height=min(420, 80 + len(ct5) * 36))
                    st.plotly_chart(fig_c, use_container_width=True)

        # --- Management review: monthly trend + alert cards (also in main Excel) ---
        et = s.get("exec_trend")
        if isinstance(et, pd.DataFrame) and not et.empty and "YearMonth" in et.columns and "Total_Spend (₹ Cr)" in et.columns:
            st.markdown("##### Monthly Procurement Spend Trend")
            st.caption("All units combined. Central = rows tagged via Central procurement keywords or central buying unit.")
            if HAS_PLOTLY:
                fig_t = go.Figure()
                fig_t.add_trace(go.Scatter(
                    x=et["YearMonth"], y=et["Total_Spend (₹ Cr)"],
                    mode="lines+markers", name="Total spend (₹ Cr)",
                    line=dict(color="#1e3a8a", width=2.5),
                ))
                fig_t.add_trace(go.Scatter(
                    x=et["YearMonth"], y=et["Central_Spend (₹ Cr)"],
                    mode="lines+markers", name="Central procurement (₹ Cr)",
                    line=dict(color="#ca8a04", width=2, dash="dash"),
                ))
                fig_t.update_layout(
                    height=380,
                    margin=dict(l=40, r=20, t=40, b=40),
                    yaxis_title="Spend (₹ Cr)",
                    xaxis_title="Month",
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                )
                st.plotly_chart(fig_t, use_container_width=True)
            else:
                st.dataframe(et, use_container_width=True, hide_index=True)

        ea = s.get("exec_alerts")
        if isinstance(ea, pd.DataFrame) and not ea.empty and "Title" in ea.columns:
            st.markdown("##### Critical Management Alerts")
            st.caption("Derived from your mapped data (regularisation, central tags, vendors, patients). Full tables are in the main Excel download.")
            n_alert = len(ea)
            for row_start in range(0, n_alert, 2):
                c1, c2 = st.columns(2)
                for j, col in enumerate([c1, c2]):
                    idx = row_start + j
                    if idx >= n_alert:
                        break
                    r = ea.iloc[idx]
                    pri = str(r.get("Priority", "Low"))
                    border = "#94a3b8"
                    if pri == "High":
                        border = "#dc2626"
                    elif pri == "Medium":
                        border = "#ca8a04"
                    elif pri == "Low":
                        border = "#2563eb"
                    with col:
                        st.markdown(
                            f"""
<div style="border-left: 4px solid {border}; background: #f8fafc; padding: 12px 14px; border-radius: 8px; margin-bottom: 10px;">
  <div style="font-size: 0.72rem; text-transform: uppercase; letter-spacing: 0.06em; color: #64748b;">{r.get("Alert_Type", "")} · {pri}</div>
  <div style="font-weight: 700; font-size: 1.02rem; color: #0f172a; margin-top: 4px;">{r.get("Title", "")}</div>
  <div style="font-size: 0.9rem; color: #334155; margin-top: 8px; line-height: 1.45;">{r.get("Detail", "")}</div>
</div>
""",
                            unsafe_allow_html=True,
                        )

    st.markdown("##### Excel exports")
    n_dl = 5 if st.session_state.report_buffer_fy_comparison is not None else 4
    d_cols = st.columns(n_dl)
    with d_cols[0]:
        st.download_button(
            label="Download Excel Report",
            data=st.session_state.report_buffer,
            file_name="purchase_analytics_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            key="download_report",
        )
    with d_cols[1]:
        if st.session_state.report_buffer_cat_unit is not None:
            st.download_button(
                label="Download Category & Unit Detailed Excel",
                data=st.session_state.report_buffer_cat_unit,
                file_name="category_unit_detailed_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="download_cat_unit",
            )
    with d_cols[2]:
        if st.session_state.report_buffer_custom is not None:
            st.download_button(
                label="Download Custom Analysis Excel",
                data=st.session_state.report_buffer_custom,
                file_name="custom_analysis_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="download_custom",
            )
        else:
            st.caption("Generate Custom Analysis below")
    with d_cols[3]:
        if st.session_state.report_buffer_grn_details is not None:
            st.download_button(
                label="Download GRN duplicate-free & FY Excel",
                data=st.session_state.report_buffer_grn_details,
                file_name="grn_duplicate_free_fy_workbook.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="download_grn_details",
            )
        else:
            st.caption("Generate GRN workbook in expander above")
    if n_dl >= 5:
        with d_cols[4]:
            if st.session_state.report_buffer_fy_comparison is not None:
                st.download_button(
                    label="Download FY Comparison Excel",
                    data=st.session_state.report_buffer_fy_comparison,
                    file_name="fy_comparison_purchase_consumption.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                    key="download_fy_comp",
                )

    if st.session_state.report_summary:
        st.divider()
        st.subheader("Operations, compliance & patient linkage")
        s = st.session_state.report_summary
        if s.get("unit_wise") is not None and isinstance(s["unit_wise"], pd.DataFrame) and not s["unit_wise"].empty:
            st.subheader("Unit-wise Summary (PO Count & GRN Value)")
            cols = ["Unit", "PO_Count"] + (["Total_GRN_Value"] if "Total_GRN_Value" in s["unit_wise"].columns else [])
            uw = s["unit_wise"][cols].copy()
            uw.columns = ["Unit", "PO Count"] + (["GRN Value"] if "Total_GRN_Value" in s["unit_wise"].columns else [])
            st.dataframe(uw, use_container_width=True, hide_index=True)
        if s.get("reg_month_wise") is not None and isinstance(s["reg_month_wise"], pd.DataFrame) and not s["reg_month_wise"].empty:
            st.subheader("Regularisation of POs (Month-wise Count)")
            st.dataframe(s["reg_month_wise"], use_container_width=True, hide_index=True)
        if s.get("insights") is not None and isinstance(s["insights"], pd.DataFrame) and not s["insights"].empty:
            st.subheader("Key Insights")
            st.dataframe(s["insights"], use_container_width=True, hide_index=True)
        if s.get("unit_reg_rank") is not None and isinstance(s["unit_reg_rank"], pd.DataFrame) and not s["unit_reg_rank"].empty:
            st.subheader("Unit-wise Regularisation Ranking (Most to Least)")
            st.dataframe(s["unit_reg_rank"], use_container_width=True, hide_index=True)
        if s.get("patient_summary") is not None and isinstance(s["patient_summary"], pd.DataFrame) and not s["patient_summary"].empty:
            st.subheader("Patient Totals by Unit (IP & OP)")
            ps = s["patient_summary"]
            cols = ["Unit", "IP_Admissions", "OP_Consultations", "Total_Patients", "% of Total IP", "% of Total OP"]
            cols = [c for c in cols if c in ps.columns]
            pt_display = ps[cols].copy()
            pt_display = pt_display.rename(columns={"IP_Admissions": "IP", "OP_Consultations": "OP"})
            st.dataframe(pt_display, use_container_width=True, hide_index=True)
            tot_ip = int(ps["IP_Admissions"].sum()) if "IP_Admissions" in ps.columns else int(pt_display["IP"].sum())
            tot_op = int(ps["OP_Consultations"].sum()) if "OP_Consultations" in ps.columns else int(pt_display["OP"].sum())
            st.caption(f"**Grand total:** IP = {tot_ip:,} | OP = {tot_op:,} | Total patients = {tot_ip + tot_op:,}")
        if s.get("patient_verification") is not None and isinstance(s["patient_verification"], pd.DataFrame) and not s["patient_verification"].empty:
            st.subheader("Patient Data Verification")
            st.dataframe(s["patient_verification"], use_container_width=True, hide_index=True)
        if s.get("patient_direct_indirect_verif") is not None and isinstance(s["patient_direct_indirect_verif"], pd.DataFrame) and not s["patient_direct_indirect_verif"].empty:
            st.subheader("Cross Verification: Patient vs Direct & Indirect Impact")
            st.caption("Direct spend should align with patient share (Expected = patient % × total direct). Indirect is facility-driven, not patient-proportional.")
            st.dataframe(s["patient_direct_indirect_verif"], use_container_width=True, hide_index=True)
        if s.get("patient_spend_by_cat") is not None and isinstance(s["patient_spend_by_cat"], pd.DataFrame) and not s["patient_spend_by_cat"].empty:
            st.subheader("Patient Spend by Category")
            st.caption("Per category: IP vs OP impact tags (from your mapper), IP-/OP-linked spend splits, and cost per patient.")
            st.dataframe(s["patient_spend_by_cat"], use_container_width=True, hide_index=True)
        chart_data = st.session_state.get("deep_impact_chart_data")
        if chart_data and HAS_PLOTLY:
            with st.expander("📊 Deep Impact Analytics — Why does HTC consume more despite fewer patients?", expanded=True):
                st.markdown("**Unit comparison: Patient volume vs spend intensity**")
                um = chart_data.get("unit_merge")
                if um is not None and not um.empty:
                    r1, r2 = st.columns(2)
                    with r1:
                        fig1 = px.bar(um, x="Unit", y="Spend_per_100_IP", title="Spend per 100 IP Admissions (₹)", color="Spend_per_100_IP", color_continuous_scale="Blues")
                        fig1.update_layout(showlegend=False, xaxis_title="Unit", yaxis_title="₹ per 100 IP")
                        st.plotly_chart(fig1, use_container_width=True)
                    with r2:
                        fig2 = px.bar(um, x="Unit", y="Total_Patients", title="Total Patient Volume (IP + OP)", color="Total_Spend", color_continuous_scale="Greens")
                        fig2.update_layout(showlegend=False, xaxis_title="Unit")
                        st.plotly_chart(fig2, use_container_width=True)
                    st.markdown("**Key insight:** Higher Spend per 100 IP with lower patient volume = higher consumption intensity.")
                    st.dataframe(um[["Unit", "IP_Admissions", "OP_Consultations", "Total_Patients", "Total_Spend", "Spend_per_100_IP", "Spend_per_1000_OP"]].rename(
                        columns={"IP_Admissions": "IP", "OP_Consultations": "OP"}
                    ), use_container_width=True, hide_index=True)
                scu = chart_data.get("spend_cat_unit")
                if scu is not None and not scu.empty:
                    st.markdown("**Category-wise spend per patient by unit**")
                    scu_display = scu.copy()
                    scu_display["Spend (lakhs)"] = (scu_display["Amount"] / 1e5).round(0)
                    cat_sel = st.selectbox("Select category to compare", options=sorted(scu_display["Category"].unique()), key="di_cat")
                    sub = scu_display[scu_display["Category"] == cat_sel]
                    if not sub.empty:
                        fig3 = px.bar(sub, x="Unit", y="Spend_per_100_IP", title=f"{cat_sel} — Spend per 100 IP by Unit",
                                     color="Spend_per_100_IP", color_continuous_scale="Reds")
                        fig3.add_hline(y=sub["Spend_per_100_IP"].mean(), line_dash="dash", annotation_text="Avg")
                        st.plotly_chart(fig3, use_container_width=True)
                        st.caption(f"Units above the dashed line consume more per patient in {cat_sel}.")
                if chart_data.get("why_consumes_more") is not None and isinstance(chart_data["why_consumes_more"], pd.DataFrame) and not chart_data["why_consumes_more"].empty:
                    st.markdown("**Why does a unit consume more despite fewer patients?** (vs all units)")
                    st.dataframe(chart_data["why_consumes_more"], use_container_width=True, hide_index=True)
                if chart_data.get("direct_indirect") is not None and isinstance(chart_data["direct_indirect"], pd.DataFrame) and not chart_data["direct_indirect"].empty:
                    st.markdown("**Direct vs Indirect impact** — IP-linked vs facility spend, plus OP-linked rows and **PO value per IP, OP, and total patient**:")
                    st.dataframe(chart_data["direct_indirect"], use_container_width=True, hide_index=True)
                if chart_data.get("patient_direct_indirect_verif") is not None and isinstance(chart_data["patient_direct_indirect_verif"], pd.DataFrame) and not chart_data["patient_direct_indirect_verif"].empty:
                    st.markdown("**Cross verification: Patient vs Direct & Indirect** — Direct spend should align with patient share; Indirect is facility-driven:")
                    st.dataframe(chart_data["patient_direct_indirect_verif"], use_container_width=True, hide_index=True)
                if chart_data.get("patient_spend_by_cat") is not None and isinstance(chart_data["patient_spend_by_cat"], pd.DataFrame) and not chart_data["patient_spend_by_cat"].empty:
                    st.markdown("**Patient Spend by Category** — columns **IP_Impact_On_Patient** / **OP_Impact_On_Patient** and split lakhs for IP vs OP:")
                    st.dataframe(chart_data["patient_spend_by_cat"], use_container_width=True, hide_index=True)
                if chart_data.get("item_drivers") is not None and isinstance(chart_data["item_drivers"], pd.DataFrame) and not chart_data["item_drivers"].empty:
                    st.markdown("**Top item drivers** — Items where unit has 20%+ higher spend per patient vs median (all units):")
                    st.dataframe(chart_data["item_drivers"].head(30), use_container_width=True, hide_index=True)
        elif chart_data and not HAS_PLOTLY:
            with st.expander("📊 Deep Impact Analytics"):
                st.info("Install plotly for charts: pip install plotly. Data is in the Category & Unit Detailed Excel.")

    # Custom Analysis section
    po_dd = st.session_state.po_deduped
    if po_dd is not None and not po_dd.empty:
        with st.expander("📌 Custom Analysis — Choose dimension & filters, then generate Excel", expanded=False):
            ca1, ca2 = st.columns([2, 3])
            with ca1:
                analysis_by = st.selectbox(
                    "Analyze by",
                    options=["Items", "Unit", "Month", "Category", "PO Type", "PO Number", "PO Amount"],
                    help="Select the dimension to group/summarize your data",
                    key="custom_analysis_by",
                )
            with ca2:
                pass
            st.caption("Optional filters (leave empty for all data):")
            items_opts = sorted(po_dd["Item"].dropna().astype(str).unique()) if "Item" in po_dd.columns else []
            units_opts = sorted([u for u in po_dd["Unit"].dropna().astype(str).unique() if u]) if "Unit" in po_dd.columns else []
            months_opts = sorted(po_dd["YearMonth"].dropna().astype(str).unique()) if "YearMonth" in po_dd.columns else []
            po_types_opts = sorted([t for t in po_dd["Order_Type"].dropna().astype(str).unique() if t]) if "Order_Type" in po_dd.columns else []
            categories_opts = sorted([c for c in po_dd["Category"].dropna().astype(str).unique() if c]) if "Category" in po_dd.columns else []
            exclude_category_opts = ["(None)"] + categories_opts

            # --- Item filter: Search + checkbox selection (e.g. type "folder" to see all folder types, tick required ones) ---
            st.markdown("**Filter by Item(s)** — Search, then tick the items you need:")
            if "cf_items_selected" not in st.session_state:
                st.session_state["cf_items_selected"] = set()
            item_search = st.text_input(
                "Search items (e.g. type 'folder' to list all folders)",
                placeholder="Type to filter items...",
                key="cf_item_search",
                help="Search shows matching items with checkboxes. Tick the ones you want.",
            )
            search_lower = (item_search or "").strip().lower()
            filtered_items = [i for i in items_opts if search_lower in i.lower()] if search_lower else items_opts
            ia1, ia2, ia3 = st.columns([2, 2, 2])
            with ia1:
                if st.button("Select all shown", key="cf_items_select_shown", help="Tick all items in the list below"):
                    st.session_state["cf_items_selected"] = st.session_state["cf_items_selected"] | set(filtered_items)
                    st.rerun()
            with ia2:
                if st.button("Clear all shown", key="cf_items_clear_shown"):
                    st.session_state["cf_items_selected"] = st.session_state["cf_items_selected"] - set(filtered_items)
                    st.rerun()
            with ia3:
                if st.button("Clear all selections", key="cf_items_clear_all"):
                    st.session_state["cf_items_selected"] = set()
                    st.rerun()
            selected_set = st.session_state["cf_items_selected"]
            item_to_idx = {it: i for i, it in enumerate(items_opts)}
            for item in filtered_items[:150]:  # limit to 150 to keep UI responsive
                idx = item_to_idx.get(item, hash(item) & 0x7FFFFFFF)
                key = f"cf_cb_{idx}"
                checked = st.checkbox(item, value=(item in selected_set), key=key)
                if checked:
                    selected_set.add(item)
                else:
                    selected_set.discard(item)
            if len(filtered_items) > 150:
                st.caption(f"Showing first 150 of {len(filtered_items)} items. Narrow your search for more.")
            filter_items = list(selected_set) if selected_set else None
            st.caption(f"✓ {len(selected_set)} item(s) selected. Leave empty above to use all items.")

            f2, f3, f4 = st.columns(3)
            with f2:
                sa2, cl2 = st.columns(2)
                with sa2:
                    if st.button("Select All", key="cf_units_all", help="Select all units at once"):
                        st.session_state["cf_units"] = list(units_opts)
                        st.rerun()
                with cl2:
                    if st.button("Clear", key="cf_units_clear"):
                        st.session_state["cf_units"] = []
                        st.rerun()
                filter_units = st.multiselect("Filter by Unit(s)", options=units_opts, key="cf_units", placeholder="All if empty")
            with f3:
                sa3, cl3 = st.columns(2)
                with sa3:
                    if st.button("Select All", key="cf_months_all"):
                        st.session_state["cf_months"] = list(months_opts)
                        st.rerun()
                with cl3:
                    if st.button("Clear", key="cf_months_clear"):
                        st.session_state["cf_months"] = []
                        st.rerun()
                filter_months = st.multiselect("Filter by Month(s)", options=months_opts, key="cf_months", placeholder="All if empty")
            with f4:
                sa4, cl4 = st.columns(2)
                with sa4:
                    if st.button("Select All", key="cf_po_types_all"):
                        st.session_state["cf_po_types"] = list(po_types_opts)
                        st.rerun()
                with cl4:
                    if st.button("Clear", key="cf_po_types_clear"):
                        st.session_state["cf_po_types"] = []
                        st.rerun()
                filter_po_types = st.multiselect("Filter by PO Type(s)", options=po_types_opts, key="cf_po_types", placeholder="All if empty")
            exclude_category = st.selectbox(
                "Exclude category",
                options=exclude_category_opts,
                help="Optionally exclude one category from the analysis (e.g. Vehicle & Transport)",
                key="cf_exclude_category",
            )
            if exclude_category == "(None)":
                exclude_category = None
            am1, am2, _ = st.columns(3)
            with am1:
                filter_po_min = st.number_input("PO Amount Min (filter)", value=0.0, min_value=0.0, step=10000.0, key="cf_po_min")
            with am2:
                filter_po_max = st.number_input("PO Amount Max (filter)", value=0.0, min_value=0.0, step=10000.0, key="cf_po_max")
            if st.button("Generate Custom Analysis Excel", type="secondary", key="gen_custom"):
                with st.spinner("Building custom analysis..."):
                    buf = build_custom_analysis_excel(
                        po_dd, col_map, analysis_by,
                        filter_items=filter_items if filter_items else None,
                        filter_units=filter_units if filter_units else None,
                        filter_months=filter_months if filter_months else None,
                        filter_po_types=filter_po_types if filter_po_types else None,
                        exclude_category=exclude_category,
                        filter_po_amount_min=filter_po_min if filter_po_min > 0 else None,
                        filter_po_amount_max=filter_po_max if filter_po_max > 0 else None,
                    )
                if buf:
                    st.session_state.report_buffer_custom = buf
                    st.success("Custom Analysis Excel ready. Download above.")
                    st.rerun()
                else:
                    st.warning("No data matches your filters. Try broader filters.")
