import streamlit as st
import pandas as pd
from invoice_to_excel import parse_pdf_stream, consolidate_invoices, generate_excel
from bulk_upload import extract_rows_from_file_a, generate_hsamuel_file

st.set_page_config(page_title="Invoice & Export Automation", page_icon="📑", layout="wide")

tab1, tab2 = st.tabs(["📄 Invoice to Excel", "📤 Excel to Bulk Upload File"])

# ==============================================================================
# TAB 1: INVOICE TO EXCEL
# ==============================================================================
with tab1:
    st.subheader("COO - Invoice PDF to Consolidated Summary")
    st.write("Upload invoice PDFs to aggregate items by HSN, separate categories, and export Consolidated Summary.")

    uploaded_pdfs = st.file_uploader(
        "Upload Invoice PDFs",
        type=["pdf"],
        accept_multiple_files=True,
        key="pdf_uploader",
        help="Select one or multiple invoice PDFs."
    )

    if uploaded_pdfs:
        with st.spinner(f"Processing {len(uploaded_pdfs)} PDF file(s)..."):
            all_parsed_docs = []
            for file in uploaded_pdfs:
                parsed = parse_pdf_stream(file)
                if parsed:
                    parsed['filename'] = file.name
                    all_parsed_docs.append(parsed)

            consolidated, invoices_list = consolidate_invoices(all_parsed_docs)

        # Prepare summary preview table
        preview_rows = []
        sr = 1
        for key, data in consolidated.items():
            kt_str = f" IN {', '.join(sorted(data['kts']))}" if data.get('kts') else ""
            base_description = f"{data.get('base_prefix', '')}{kt_str}"
            items_str = ", ".join(data['item_names'])
            desc_text = f"{base_description}-{items_str}-{data['qty']} {data['unit']}"

            preview_rows.append({
                "SR": sr,
                "HSN": data['hsn'],
                "DESCRIPTION": desc_text,
                "GrossWt": round(data['gross_wt'], 3),
                "NET WT": round(data.get('net_wt', 0.0), 3),
                "QTY": data['qty'],
                "AMT": round(data['amount'], 2),
                "AMT INR": round(data.get('amt_inr', 0.0), 2)
            })
            sr += 1

        df_preview = pd.DataFrame(preview_rows)

        # Metric summary cards
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Gross Wt (Gms)", f"{df_preview['GrossWt'].sum():.3f}")
        c2.metric("Net Wt (Gms)", f"{df_preview['NET WT'].sum():.3f}")
        c3.metric("Quantity", f"{df_preview['QTY'].sum():,}")
        c4.metric("Amount (USD)", f"${df_preview['AMT'].sum():,.2f}")
        c5.metric("Amount (INR)", f"₹{df_preview['AMT INR'].sum():,.2f}")

        st.dataframe(df_preview, use_container_width=True)

        excel_file = generate_excel(consolidated, invoices_list)
        st.download_button(
            label="📥 Download Consolidated Excel File",
            data=excel_file,
            file_name="Consolidated_Invoice_Summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )


# ==============================================================================
# TAB 2: EXCEL TO BULK UPLOAD FILE (H SAMUEL)
# ==============================================================================
with tab2:
    st.subheader("COO - Generate  Bulk Upload File of Sales")
    st.write("Upload File A (`Consolidated_Invoice_Summary.xlsx`) to map and export into the Bulk Upload template.")

    file_a = st.file_uploader(
        "Upload Consolidated Invoice Summary (File A)",
        type=["xlsx"],
        key="file_a_uploader",
        help="Select the generated Consolidated Summary Excel file."
    )

    if file_a is not None:
        try:
            extracted_rows = extract_rows_from_file_a(file_a)
            st.success(f"Extracted {len(extracted_rows)} valid product rows from Column A.")

            # Preview the extracted items
            df_rows = pd.DataFrame(extracted_rows)
            st.dataframe(df_rows, use_container_width=True)

            # Generate H Samuel file with thin borders
            file_a.seek(0)
            output_buffer = generate_hsamuel_file(file_a, template_path="H SAMUEL CooExportProductItems.xls")

            st.download_button(
                label="📥 Download Bulk Upload File (.xls)",
                data=output_buffer,
                file_name="Bulk_Upload.xls",
                mime="application/vnd.ms-excel"
            )
        except Exception as e:
            st.error(f"Error processing file: {e}")