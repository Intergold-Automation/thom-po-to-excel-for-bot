import os
from datetime import datetime
import pandas as pd
import streamlit as st

from report_generator import process_orders_to_zip

TEMPLATE_FILE = "COM-10310.xlsx"

st.set_page_config(
    page_title="PO PDF to Excel Converter",
    page_icon="📄",
    layout="wide",
)

st.title("PO PDF Extractor & Format Generator")
st.caption(
    "Upload one or more PO PDFs along with the Suffix Style Lookup Excel file to generate "
    "the combined master Excel, LGD Excel, and Mined Excel files in a ZIP archive."
)

# Verify template availability in project directory
if not os.path.exists(TEMPLATE_FILE):
    st.error(
        f"Missing required template file **`{TEMPLATE_FILE}`** in the project directory "
        f"(`{os.getcwd()}`). Please place `{TEMPLATE_FILE}` in this folder and refresh."
    )
    st.stop()

col1, col2 = st.columns(2)

with col1:
    uploaded_pdfs = st.file_uploader(
        "1. Upload PO PDF Files (Multiple allowed)",
        type=["pdf"],
        accept_multiple_files=True,
    )

with col2:
    lookup_excel = st.file_uploader(
        "2. Upload Suffix Style Lookup Excel (.xlsx / .xlsm)",
        type=["xlsx", "xlsm"],
        accept_multiple_files=False,
    )

st.divider()

if st.button("Generate Output ZIP", type="primary", disabled=not (uploaded_pdfs and lookup_excel)):
    with st.spinner("Extracting PDF orders and building Excel files..."):
        try:
            pdf_inputs = [(f.name, f.read()) for f in uploaded_pdfs]
            zip_bytes, summary = process_orders_to_zip(
                uploaded_pdfs=pdf_inputs,
                lookup_file=lookup_excel,
                template_path=TEMPLATE_FILE,
            )

            # Display Errors (if any PDFs failed)
            if summary["errors"]:
                st.error("Errors encountered while processing some files:")
                for err in summary["errors"]:
                    st.write(f"- {err}")

            # Display Warnings (e.g., unmatched suffixes left blank)
            if summary["warnings"]:
                with st.expander(f"Warnings ({len(summary['warnings'])} PO(s) had unmatched suffixes)", expanded=True):
                    for warn in summary["warnings"]:
                        st.warning(warn)

            # Display Summary Metrics
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("PDFs Processed", f"{summary['successful_pdfs']} / {summary['total_pdfs']}")
            m2.metric("Total Order Rows", summary["total_rows"])
            m3.metric("Lookup Suffixes Loaded", summary["lookup_entries"])
            m4.metric("LGD / Mined Rows", f"{summary['lgd_rows']} / {summary['mined_rows']}")

            if summary["details"]:
                st.subheader("Processed PO Summary")
                st.dataframe(pd.DataFrame(summary["details"]), width='stretch', hide_index=True)

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            st.download_button(
                label="Download Output ZIP",
                data=zip_bytes,
                file_name=f"PO_Output_{timestamp}.zip",
                mime="application/zip",
                type="primary",
            )

        except Exception as e:
            st.error(f"Processing failed: {str(e)}")