import io
import os
import openpyxl
import xlrd
import xlwt
from xlutils.copy import copy

# ----------------- Bordered Styles (Matching Template) -----------------
# Arial 10pt with thin black borders around all four sides
STYLE_TEXT = xlwt.easyxf(
    'font: name Arial, height 200;'
    'borders: left thin, right thin, top thin, bottom thin;'
    'align: vert bottom;'
)

STYLE_CENTER = xlwt.easyxf(
    'font: name Arial, height 200;'
    'borders: left thin, right thin, top thin, bottom thin;'
    'align: horz center, vert bottom;'
)

STYLE_WEIGHT = xlwt.easyxf(
    'font: name Arial, height 200;'
    'borders: left thin, right thin, top thin, bottom thin;'
    'align: horz right, vert bottom;',
    num_format_str='0.000'
)

STYLE_AMOUNT = xlwt.easyxf(
    'font: name Arial, height 200;'
    'borders: left thin, right thin, top thin, bottom thin;'
    'align: horz right, vert bottom;',
    num_format_str='0.00'
)

STYLE_BLANK = xlwt.easyxf('')  # Clears excess template rows without leaving borders


def extract_rows_from_file_a(file_input):
    """
    Extracts valid data rows from File A (Consolidated Summary).
    Accepts either a file path string or a file-like buffer (e.g. Streamlit uploader).
    """
    wb = openpyxl.load_workbook(file_input, data_only=True)
    ws = wb.active
    
    extracted = []
    
    # Rows start after header (row 3 onwards)
    for row_idx in range(3, ws.max_row + 1):
        sr_val = ws.cell(row=row_idx, column=1).value
        
        # Only select rows where Column A has a serial number
        if sr_val is not None:
            str_sr = str(sr_val).strip()
            if str_sr.isdigit() or isinstance(sr_val, (int, float)):
                hsn = ws.cell(row=row_idx, column=2).value
                desc = ws.cell(row=row_idx, column=3).value
                gross_wt = ws.cell(row=row_idx, column=4).value
                net_wt = ws.cell(row=row_idx, column=5).value
                amt = ws.cell(row=row_idx, column=7).value
                amt_inr = ws.cell(row=row_idx, column=8).value
                
                # Format HSN cleanly as string without trailing .0
                hsn_str = str(int(hsn)) if isinstance(hsn, (int, float)) else str(hsn or "").strip()

                extracted.append({
                    "hsn": hsn_str,
                    "description": str(desc or "").strip(),
                    "gross_wt": float(gross_wt or 0.0),
                    "net_wt": float(net_wt or 0.0),
                    "amt": float(amt or 0.0),
                    "amt_inr": float(amt_inr or 0.0)
                })
                
    return extracted


def generate_hsamuel_file(file_a_input, template_path="H SAMUEL CooExportProductItems.xls", output_target=None):
    """
    Fills the H Samuel XLS template with data from File A.
    output_target: can be a file path string, an io.BytesIO buffer, or None (returns BytesIO).
    """
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template file '{template_path}' not found in project directory.")

    # 1. Read input data
    data_rows = extract_rows_from_file_a(file_a_input)

    # 2. Read XLS template with formatting
    rb = xlrd.open_workbook(template_path, formatting_info=True)
    r_sheet = rb.sheet_by_index(0)
    
    wb_out = copy(rb)
    w_sheet = wb_out.get_sheet(0)

    # 3. Clear existing template dummy rows (Columns A to N)
    for r in range(1, max(r_sheet.nrows, len(data_rows) + 5)):
        for c in range(14):
            w_sheet.write(r, c, "", STYLE_BLANK)

    # 4. Write data with full cell borders and proper formats
    for i, item in enumerate(data_rows):
        target_row = i + 1  # Row 2 in Excel (0-indexed)
        
        # Col A (0): Itchs Code
        w_sheet.write(target_row, 0, item["hsn"], STYLE_TEXT)
        # Col B (1): Hs Code
        w_sheet.write(target_row, 1, item["hsn"], STYLE_TEXT)
        # Col C (2): Description
        w_sheet.write(target_row, 2, item["description"], STYLE_TEXT)
        # Col D (3): Net Quantity
        w_sheet.write(target_row, 3, item["net_wt"], STYLE_WEIGHT)
        # Col E (4): Net Quantity UOM
        w_sheet.write(target_row, 4, "GRAMS (GMS)", STYLE_TEXT)
        # Col F (5): Item Invoice Value (Currency)
        w_sheet.write(target_row, 5, item["amt"], STYLE_AMOUNT)
        # Col G (6): Marks & Number
        w_sheet.write(target_row, 6, "1", STYLE_CENTER)
        # Col H (7): Number and Kind of Packages
        w_sheet.write(target_row, 7, "BOX", STYLE_CENTER)
        # Col I (8): Gross Qty
        w_sheet.write(target_row, 8, item["gross_wt"], STYLE_WEIGHT)
        # Col J (9): Gross Qty UOM
        w_sheet.write(target_row, 9, "GRAMS (GMS)", STYLE_TEXT)
        # Col K (10): Quantity to be printed in Coo
        w_sheet.write(target_row, 10, "Gross Quantity", STYLE_TEXT)
        # Col L (11): Item FOB Value (Currency)
        w_sheet.write(target_row, 11, item["amt"], STYLE_AMOUNT)
        # Col M (12): Item FOB Value (INR)
        w_sheet.write(target_row, 12, item["amt_inr"], STYLE_AMOUNT)
        # Col N (13): Item FOB Value (USD)
        w_sheet.write(target_row, 13, item["amt"], STYLE_AMOUNT)

    # 5. Output handling
    if isinstance(output_target, str):
        wb_out.save(output_target)
        return output_target
    else:
        buffer = output_target if isinstance(output_target, io.BytesIO) else io.BytesIO()
        wb_out.save(buffer)
        buffer.seek(0)
        return buffer