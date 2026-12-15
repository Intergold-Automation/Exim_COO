# EXIM COO — Invoice & Export Automation

A simple web app built with **Streamlit** that automates Certificate of Origin (COO) export documentation. It reads multiple invoice PDFs, combines item totals by HSN code, and generates a ready-to-upload `.xls` bulk file for export filing.

🌐 **Live App:** [https://exim-coo.streamlit.app/](https://exim-coo.streamlit.app/)

---

## 🎯 Overall Purpose

Preparing export and Certificate of Origin (COO) paperwork manually takes a lot of time and can lead to calculation mistakes. This tool automates the entire two-step workflow:

1. **Consolidate Invoices:** Extracts product details, weights, quantities, and USD/INR values from one or more invoice PDFs and groups them into a clean summary Excel file (`Consolidated_Invoice_Summary.xlsx`).
2. **Generate Bulk Upload File:** Takes that consolidated summary Excel file and automatically fills out the official `.xls` template (`Bulk_Upload.xls`) required for portal upload.

---

## 🔄 Overall Flow of Information

```text
┌─────────────────────────┐
│   1. Invoice PDFs       │  (One or multiple export invoice PDFs)
└───────────┬─────────────┘
            │  pdfminer.six extracts Invoice No., Date, Conv. Rate,
            │  8-digit HSN Code, Karat (KT), Weights, Qty & USD Amount
            ▼
┌─────────────────────────┐
│  2. Data Consolidation  │  Groups items by HSN, Unit (PCS/PRS) & Category,
│  (invoice_to_excel.py)  │  sums weights/amounts, and calculates INR totals
└───────────┬─────────────┘
            │
            ▼
┌─────────────────────────┐
│ 3. Consolidated Summary │  Downloads as: Consolidated_Invoice_Summary.xlsx
│       (File A)          │  (Includes totals row & list of invoice numbers)
└───────────┬─────────────┘
            │  openpyxl reads valid product rows (Column A serial numbers)
            ▼
┌─────────────────────────┐
│  4. Template Mapping    │  Clears dummy rows in H SAMUEL CooExportProductItems.xls
│    (bulk_upload.py)     │  and maps all 14 required columns with cell borders
└───────────┬─────────────┘
            │
            ▼
┌─────────────────────────┐
│  5. Bulk Upload File    │  Downloads as: Bulk_Upload.xls (Ready for portal upload)
└─────────────────────────┘
```

### Step-by-Step Data Transformation
1. **PDF Parsing (`parse_pdf_stream`):** Reads the first page of each PDF to capture the invoice number, date, 8-digit HSN code, product description, and line items (`PCS` or `PRS`), and reads the last page to find the USD-to-INR conversion rate (`Conv Rs.`).
2. **Grouping & Math (`consolidate_invoices`):** Combines items that share the same HSN code and unit (while keeping special `+` categories separate), merges unique item names and gold karats (e.g., `9KT`, `14KT`, `18KT`), and sums up Gross Weight, Net Weight, Quantity, USD Amount, and INR Amount.
3. **Summary Sheet Creation (`generate_excel`):** Builds a formatted Excel table with `=SUM(...)` totals and a reference list of all processed invoice numbers and dates at the bottom.
4. **Bulk Template Filling (`generate_hsamuel_file`):** Reads only the numbered product rows from File A (ignoring blank spacer rows and the `TOTAL` row) and writes them into `H SAMUEL CooExportProductItems.xls` across Columns A to N with standard UOMs (`GRAMS (GMS)`, `BOX`, `Gross Quantity`).

---

## 🚀 How to Use

### Option 1: Use the Online Web App (Recommended)
Open **[https://exim-coo.streamlit.app/](https://exim-coo.streamlit.app/)** in your browser—no installation needed.

#### Step 1 — Convert Invoice PDFs to Consolidated Excel
1. Go to the **Invoice to Excel** tab.
2. Click **Browse files** and upload one or more invoice `.pdf` files.
3. Review the summary metrics (Gross Weight, Net Weight, Quantity, USD Amount, INR Amount) and the preview table on screen.
4. Click **Download Consolidated Excel File** to save `Consolidated_Invoice_Summary.xlsx`.

#### Step 2 — Convert Consolidated Excel to Bulk Upload File
1. Switch to the **Excel to Bulk Upload File** tab.
2. Upload the `Consolidated_Invoice_Summary.xlsx` file you downloaded in Step 1.
3. Check the extracted product rows shown in the preview table.
4. Click **Download Bulk Upload File (.xls)** to save `Bulk_Upload.xls`.

---

### Option 2: Run Locally on Your Computer

1. **Clone or download this repository** and open a terminal inside the project folder.
2. **Install the required Python libraries:**
   ```bash
   pip install -r requirements.txt
   ```
3. **Start the Streamlit app:**
   ```bash
   streamlit run app.py
   ```
4. Your browser will automatically open the app at `http://localhost:8501`.

---

## 📁 Project Structure

| File | Description |
| :--- | :--- |
| `app.py` | Main Streamlit user interface with two tabs, metric cards, data previews, and download buttons. |
| `invoice_to_excel.py` | Reads invoice PDFs, extracts item details and conversion rates, consolidates data by HSN, and creates `Consolidated_Invoice_Summary.xlsx`. |
| `bulk_upload.py` | Extracts valid rows from the consolidated Excel file and populates the `.xls` template with proper formatting and borders. |
| `H SAMUEL CooExportProductItems.xls` | Base Excel template used to generate the final `Bulk_Upload.xls` file. |
| `requirements.txt` | List of Python packages needed to run the project. |

---

## ⚠️ Important Notes

- **Keep the Template File in Place:** `H SAMUEL CooExportProductItems.xls` must stay in the root folder alongside `app.py` and `bulk_upload.py`, otherwise Tab 2 will raise a `FileNotFoundError`.
- **Do Not Modify Serial Numbers in File A:** Tab 2 identifies valid product rows by checking for numeric serial numbers in **Column A** (starting from Row 3). If you manually edit `Consolidated_Invoice_Summary.xlsx` before uploading it to Tab 2, make sure the `SR` numbers remain intact.
- **Text-Based PDFs Only:** The PDF parser extracts selectable text directly from the PDF layout (`pdfminer.six`), so uploaded invoices must be digital/text-based PDFs rather than scanned images.