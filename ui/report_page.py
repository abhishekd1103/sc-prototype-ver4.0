"""
ui/report_page.py — Version 4
═══════════════════════════════
Report Generation Page:
  • Logo upload (consultant + client)
  • Dynamic column selection (pre-populated from column_config.py)
  • DOCX report download
  • Formatted Excel download (all scenarios)
"""
from __future__ import annotations
import io
from datetime import date
import pandas as pd
import streamlit as st
from reporting.report_builder import build_report
from reporting.column_config  import (
    BUS_COLUMN_MAP, LVCB_COLUMN_MAP, HVCB_COLUMN_MAP,
    BUS_DEFAULT_COLS, LVCB_DEFAULT_COLS, HVCB_DEFAULT_COLS,
    get_default_col_config, build_col_map,
)
from utils.excel_export import export_all_scenarios


def _collect_auto_annexures(processed: dict) -> list:
    """Build auto-annexures from FAIL / Conditional items."""
    anx = []
    for sc_name, data in processed.items():
        frames = []
        for eq_type, id_col in [("bus","bus_id"),("lvcb","cb_id"),("hvcb","cb_id")]:
            df = data.get(eq_type)
            if df is None or "overall_status" not in df.columns:
                continue
            fails = df[df.overall_status.isin(["FAIL","PASS (Conditional)"])].copy()
            if not fails.empty:
                fails["equipment_type"] = eq_type.upper()
                frames.append(fails)
        if frames:
            anx.append({
                "title":        f"Non-Compliant Devices — {sc_name}",
                "content_type": "table",
                "data":         pd.concat(frames, ignore_index=True),
            })
    return anx


def render_report_page():
    st.markdown("## 📄 Report Generation")

    if not st.session_state.get("processing_done"):
        st.warning("No processed data. Upload and run processing first.")
        if st.button("Go to Upload"):
            st.session_state.active_page = "Upload"
            st.rerun()
        return

    processed = st.session_state.processed
    mode      = st.session_state.processing_mode
    meta      = st.session_state.get("project_meta", {})

    # ── Layout ────────────────────────────────────────────────────────────────
    col_cfg, col_logo, col_cols = st.columns([1, 1, 2])

    with col_cfg:
        st.markdown("### Report Config")
        report_type = st.text_input("Report Type:", value="Equipment Duty Evaluation Report")
        report_date = st.date_input("Report Date:", value=date.today())
        conclusion  = st.text_area("Conclusion:",
            value="The SC Fault Study has been completed in accordance with IEC 60909-0:2016.",
            height=70)
        st.markdown("---")
        st.markdown("**Custom Annexures**")
        custom_files = st.file_uploader(
            "Upload additional Excel annexures:",
            type=["xlsx"], accept_multiple_files=True, key="custom_anx",
        )

    with col_logo:
        st.markdown("### Logos *(optional)*")
        st.caption("PNG or JPG — displayed at 35 mm wide on cover page")
        consultant_logo = st.file_uploader(
            "Consultant Logo:", type=["png","jpg","jpeg"], key="consultant_logo_upload"
        )
        client_logo = st.file_uploader(
            "Client Logo:", type=["png","jpg","jpeg"], key="client_logo_upload"
        )
        if consultant_logo:
            st.image(consultant_logo, width=120, caption="Consultant preview")
        if client_logo:
            st.image(client_logo, width=120, caption="Client preview")
        st.markdown("---")
        tmpl = st.session_state.get("report_template")
        st.markdown("**Template**")
        if tmpl:
            st.success("✅ Template uploaded — styles + header/footer active")
        else:
            st.info("No template — default styles will be used")

    with col_cols:
        st.markdown("### Report Table Columns")
        st.caption(
            "Select which columns appear in result tables. "
            "To change column labels, edit **reporting/column_config.py**."
        )
        tab_b, tab_l, tab_h = st.tabs(["Bus", "LVCB", "HVCB"])

        with tab_b:
            bus_sel = st.multiselect(
                "Bus columns:", list(BUS_COLUMN_MAP.keys()),
                default=BUS_DEFAULT_COLS,
                format_func=lambda k: BUS_COLUMN_MAP.get(k, k),
                key="rpt_bus_cols",
            )
        with tab_l:
            lvcb_sel = st.multiselect(
                "LVCB columns:", list(LVCB_COLUMN_MAP.keys()),
                default=LVCB_DEFAULT_COLS,
                format_func=lambda k: LVCB_COLUMN_MAP.get(k, k),
                key="rpt_lvcb_cols",
            )
        with tab_h:
            hvcb_sel = st.multiselect(
                "HVCB columns:", list(HVCB_COLUMN_MAP.keys()),
                default=HVCB_DEFAULT_COLS,
                format_func=lambda k: HVCB_COLUMN_MAP.get(k, k),
                key="rpt_hvcb_cols",
            )

    col_config = {
        "bus":  build_col_map(BUS_COLUMN_MAP,  bus_sel  or BUS_DEFAULT_COLS),
        "lvcb": build_col_map(LVCB_COLUMN_MAP, lvcb_sel or LVCB_DEFAULT_COLS),
        "hvcb": build_col_map(HVCB_COLUMN_MAP, hvcb_sel or HVCB_DEFAULT_COLS),
    }

    # ── Pre-generation summary ─────────────────────────────────────────────────
    st.markdown("---")
    st.markdown("### Pre-Generation Review")
    for sc_name, data in processed.items():
        with st.expander(f"📋 {sc_name}", expanded=False):
            for eq_type in ("bus", "lvcb", "hvcb"):
                df = data.get(eq_type)
                if df is None or df.empty:
                    st.caption(f"{eq_type.upper()}: No data")
                    continue
                total = len(df)
                excl  = int((df.overall_status == "EXCLUDED").sum()) if "overall_status" in df.columns else 0
                pass_ = int((df.overall_status == "PASS").sum()) if "overall_status" in df.columns else 0
                fail_ = int((df.overall_status == "FAIL").sum()) if "overall_status" in df.columns else 0
                icon  = "🟢" if fail_ == 0 else "🔴"
                st.markdown(
                    f"{icon} **{eq_type.upper()}**: {total} total · "
                    f"{pass_} Pass · {fail_} Fail · {excl} Excluded"
                )

    if mode == "Scenario Comparison Mode":
        cr = st.session_state.get("comparison_result")
        if cr:
            st.info("✅ Comparison data ready.")
        else:
            st.warning("⚠️ Visit **Scenario Comparison** page first to generate comparison data.")

    # ── Generate buttons ──────────────────────────────────────────────────────
    st.markdown("---")
    c_docx, c_excel = st.columns(2)

    with c_docx:
        if st.button("📄 Generate DOCX Report", type="primary", use_container_width=True):
            context = {
                **meta,
                "report_type": report_type,
                "report_date": str(report_date),
                "conclusion":  conclusion,
                "scenarios": [
                    {"name": s, "description": f"Scenario {i+1}",
                     "fault_types": ["Three-Phase Fault","Single Line to Ground Fault"]}
                    for i, s in enumerate(processed.keys())
                ],
            }
            auto_anx   = _collect_auto_annexures(processed)
            custom_anx = []
            for f in (custom_files or []):
                try:
                    df = pd.read_excel(io.BytesIO(f.getvalue()))
                    custom_anx.append({
                        "title":        f.name.replace(".xlsx",""),
                        "content_type": "table", "data": df,
                    })
                except Exception as e:
                    st.warning(f"Could not parse '{f.name}': {e}")

            with st.spinner("Building report…"):
                try:
                    report_bytes = build_report(
                        template_bytes        = st.session_state.get("report_template"),
                        context               = context,
                        processed             = processed,
                        mode                  = mode,
                        enable_ib_checks      = st.session_state.get("enable_ib_checks", False),
                        comparison_result     = st.session_state.get("comparison_result"),
                        annexures             = auto_anx + custom_anx,
                        report_col_config     = col_config,
                        consultant_logo_bytes = consultant_logo.getvalue() if consultant_logo else None,
                        client_logo_bytes     = client_logo.getvalue()     if client_logo     else None,
                    )
                    proj  = meta.get("project_name","Project").replace(" ","_")
                    fname = f"SC_Report_{proj}_{report_date}.docx"
                    st.success("✅ Report generated!")
                    st.download_button(
                        "⬇️  Download Report (.docx)",
                        data=report_bytes, file_name=fname,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary", use_container_width=True,
                    )
                except Exception as e:
                    import traceback
                    st.error(f"Report generation failed: {e}")
                    with st.expander("Error details"):
                        st.code(traceback.format_exc())

    with c_excel:
        if st.button("📊 Export Processed Excel", use_container_width=True):
            with st.spinner("Building Excel workbook…"):
                try:
                    excel_bytes = export_all_scenarios(processed, col_config)
                    proj  = meta.get("project_name","Project").replace(" ","_")
                    fname = f"SC_Processed_{proj}_{report_date}.xlsx"
                    st.success("✅ Excel ready!")
                    st.download_button(
                        "⬇️  Download Processed Results (.xlsx)",
                        data=excel_bytes, file_name=fname,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
                except Exception as e:
                    import traceback
                    st.error(f"Excel export failed: {e}")
                    with st.expander("Error details"):
                        st.code(traceback.format_exc())
