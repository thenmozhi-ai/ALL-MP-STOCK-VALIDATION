"""
Stock Validation Console — Streamlit edition.

Same reconciliation logic as the FastAPI backend (see validation.py), wrapped
in a single-file Streamlit UI so it can be deployed straight from GitHub on
Streamlit Community Cloud with no separate backend to host.
"""
import streamlit as st

import validation as v

st.set_page_config(page_title="Stock Validation Console", page_icon="📦", layout="wide")

st.markdown(
    """
    <style>
    .block-container { padding-top: 2rem; max-width: 1180px; }
    .lane-title { font-size: 1.05rem; font-weight: 700; margin-bottom: 0.2rem; }
    .lane-caption { color: #6b7580; font-size: 0.85rem; margin-bottom: 0.8rem; }
    .stFileUploader label { font-weight: 600 !important; font-size: 0.85rem !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("📦 Stock Validation Console")
st.caption(
    "Reconcile Expected Stock against live marketplace inventory — Lazada, Shopee, "
    "Shopify, TikTok — plus an optional warehouse (MP + DTC) cross-check."
)

st.divider()

lz_col, sh_col, sf_col, tk_col = st.columns(4)

with lz_col:
    st.markdown('<div class="lane-title">01 · Lazada</div>', unsafe_allow_html=True)
    st.markdown('<div class="lane-caption">optional unless you upload its StockValidation file</div>', unsafe_allow_html=True)
    lazada_stockval = st.file_uploader("StockValidation report", type=["csv"], key="lazada_stockval",
                                        help="Graas_Report-_stockValidation-lazada-*.csv")
    lazada_pricestock = st.file_uploader("Price & Stock export", type=["xlsx"], key="lazada_pricestock",
                                          help="pricestock*.xlsx — live SellerSKU quantities")

with sh_col:
    st.markdown('<div class="lane-title">02 · Shopee</div>', unsafe_allow_html=True)
    st.markdown('<div class="lane-caption">optional unless you upload its StockValidation file</div>', unsafe_allow_html=True)
    shopee_stockval = st.file_uploader("StockValidation report", type=["csv"], key="shopee_stockval",
                                        help="Graas_Report-_stockValidation-shopee-*.csv")
    shopee_mass_update = st.file_uploader("Mass Update Sales Info", type=["xlsx"], key="shopee_mass_update",
                                           help="mass_update_sales_info*.xlsx — live stock")

with sf_col:
    st.markdown('<div class="lane-title">03 · Shopify</div>', unsafe_allow_html=True)
    st.markdown('<div class="lane-caption">optional unless you upload its StockValidation file</div>', unsafe_allow_html=True)
    shopify_stockval = st.file_uploader("StockValidation report", type=["csv"], key="shopify_stockval",
                                         help="Graas_Report-_stockValidation-shopify-*.csv")
    shopify_inventory_export = st.file_uploader("Inventory export", type=["csv"], key="shopify_inventory_export",
                                                 help="inventory_export*.csv — On hand (current) per SKU")

with tk_col:
    st.markdown('<div class="lane-title">04 · TikTok</div>', unsafe_allow_html=True)
    st.markdown('<div class="lane-caption">optional unless you upload its StockValidation file</div>', unsafe_allow_html=True)
    tiktok_stockval = st.file_uploader("StockValidation report", type=["csv"], key="tiktok_stockval",
                                        help="Graas_Report-_stockValidation-tiktok-*.csv")
    tiktok_batchedit = st.file_uploader("Seller Center batch-edit export", type=["xlsx"], key="tiktok_batchedit",
                                         help="Tiktoksellercenter_batchedit*.xlsx — live stock")

st.divider()
st.markdown('<div class="lane-title">05 · Warehouse (optional)</div>', unsafe_allow_html=True)
wh_col1, wh_col2 = st.columns(2)
with wh_col1:
    mp_inventory_report = st.file_uploader("MP Inventory Report", type=["xlsx"], key="mp_inventory_report",
                                            help="MP_*-_Inventory_Report_*.xlsx")
with wh_col2:
    dtc_inventory_report = st.file_uploader("DTC Inventory Report", type=["xlsx"], key="dtc_inventory_report",
                                             help="DTC_*-_Inventory_Report_*.xlsx")

st.divider()

any_stockval = any([lazada_stockval, shopee_stockval, shopify_stockval, tiktok_stockval])
run = st.button("Run validation", type="primary", disabled=not any_stockval)

if not any_stockval:
    st.caption("Upload at least one marketplace's StockValidation report to begin.")

if run:
    with st.spinner("Reconciling stock…"):
        marketplace_results = {}
        marketplace_frames_for_warehouse = {}

        if lazada_stockval:
            lookup = v.build_lazada_lookup(lazada_pricestock.read()) if lazada_pricestock else {}
            df = v.process_marketplace(lazada_stockval.read(), lookup, "NOT IN LAZADA", has_live_file=bool(lazada_pricestock))
            marketplace_results["Lazada"] = (df, "NOT IN LAZADA", bool(lazada_pricestock))
            marketplace_frames_for_warehouse["Lazada"] = df

        if shopee_stockval:
            lookup = v.build_shopee_lookup(shopee_mass_update.read()) if shopee_mass_update else {}
            df = v.process_marketplace(shopee_stockval.read(), lookup, "NOT IN SHOPEE", has_live_file=bool(shopee_mass_update))
            marketplace_results["Shopee"] = (df, "NOT IN SHOPEE", bool(shopee_mass_update))
            marketplace_frames_for_warehouse["Shopee"] = df

        if shopify_stockval:
            lookup = v.build_shopify_lookup(shopify_inventory_export.read()) if shopify_inventory_export else {}
            df = v.process_marketplace(shopify_stockval.read(), lookup, "NOT IN SHOPIFY", has_live_file=bool(shopify_inventory_export))
            marketplace_results["Shopify"] = (df, "NOT IN SHOPIFY", bool(shopify_inventory_export))
            marketplace_frames_for_warehouse["Shopify"] = df

        if tiktok_stockval:
            lookup = v.build_tiktok_lookup(tiktok_batchedit.read()) if tiktok_batchedit else {}
            df = v.process_marketplace(tiktok_stockval.read(), lookup, "NOT IN TIKTOK", has_live_file=bool(tiktok_batchedit))
            marketplace_results["TikTok"] = (df, "NOT IN TIKTOK", bool(tiktok_batchedit))
            marketplace_frames_for_warehouse["TikTok"] = df

        mp_bytes = mp_inventory_report.read() if mp_inventory_report else None
        dtc_bytes = dtc_inventory_report.read() if dtc_inventory_report else None
        warehouse_df = v.build_warehouse_frame(mp_bytes, dtc_bytes, marketplace_frames_for_warehouse)

        workbook_bytes = v.build_workbook(marketplace_results, warehouse_df)
        summary = v.summarize(marketplace_results, warehouse_df)

    st.success("Validation complete.")
    st.subheader("Results")

    cols = st.columns(len(marketplace_results) + (1 if warehouse_df is not None else 0))

    for col, (name, (df, not_found_label, has_live)) in zip(cols, marketplace_results.items()):
        with col:
            st.markdown(f"**{name}**")
            if not has_live:
                st.metric("Total SKUs", len(df))
                st.caption("No live stock file uploaded — showing StockValidation data only.")
            else:
                matched = int((df["Remark"] == "TRUE").sum())
                total = len(df)
                accuracy = round(matched / total * 100, 1) if total else 0
                st.metric("Accuracy", f"{accuracy}%")
                st.write(f"Total SKUs: **{total}**")
                st.write(f"✅ Matched: **{matched}**")
                st.write(f"🔴 Stock Mismatch: **{int((df['Remark'] == 'Stock Mismatch').sum())}**")
                st.write(f"🟠 Update 0: **{int((df['Remark'] == 'UPDATE 0').sum())}**")
                st.write(f"🟠 Update Stock: **{int((df['Remark'] == 'UPDATE STOCK').sum())}**")
                st.write(f"⚪ Not Found: **{int((df['Remark'] == not_found_label).sum())}**")

    if warehouse_df is not None:
        with cols[-1]:
            st.markdown("**Warehouse (MP + DTC)**")
            st.write(f"SKUs: **{len(warehouse_df)}**")
            if "MP Warehouse Stock" in warehouse_df.columns:
                st.write(f"Total MP Stock: **{int(warehouse_df['MP Warehouse Stock'].sum())}**")
            if "DTC Warehouse Stock" in warehouse_df.columns:
                st.write(f"Total DTC Stock: **{int(warehouse_df['DTC Warehouse Stock'].sum())}**")

    st.download_button(
        "⬇️ Download full report (.xlsx)",
        data=workbook_bytes,
        file_name="Stock_Validation_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    with st.expander("Preview tables"):
        for name, (df, _, _) in marketplace_results.items():
            st.markdown(f"**{name}**")
            st.dataframe(df, use_container_width=True, height=250)
        if warehouse_df is not None:
            st.markdown("**Warehouse**")
            st.dataframe(warehouse_df, use_container_width=True, height=250)
