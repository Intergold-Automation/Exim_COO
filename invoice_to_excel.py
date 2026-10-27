import io
import re
from collections import OrderedDict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from pdfminer.high_level import extract_pages
from pdfminer.layout import LTTextContainer, LTTextLineHorizontal


def parse_pdf_stream(pdf_file):
    """Parses a single PDF file buffer and extracts item and invoice details."""
    lines = []
    pdf_bytes = io.BytesIO(pdf_file.read())
    pages = list(extract_pages(pdf_bytes))

    if not pages:
        return None

    page_1 = pages[0]
    last_page = pages[-1]

    for element in page_1:
        if isinstance(element, LTTextContainer):
            for text_line in element:
                if isinstance(text_line, LTTextLineHorizontal):
                    t = text_line.get_text().strip()
                    if t:
                        lines.append((text_line.bbox, t))

    if not lines:
        return None

    invoice_no = "UNKNOWN"
    invoice_date = ""
    conv_rate = 1.0

    last_page_text = ""
    for element in last_page:
        if isinstance(element, LTTextContainer):
            last_page_text += " " + element.get_text()

    m_conv = re.search(r'Conv\s*Rs\.?\s*[:\-]?\s*([0-9]+\.[0-9]+)', last_page_text, re.IGNORECASE)
    if m_conv:
        conv_rate = float(m_conv.group(1))

    lines_sorted = sorted(lines, key=lambda x: -x[0][1])
    for bbox, text in lines_sorted:
        if invoice_no == "UNKNOWN":
            m_inv = re.search(r'\b[A-Za-z]{2,4}-\d+\b', text)
            if m_inv:
                invoice_no = m_inv.group(0).upper()

        if not invoice_date and bbox[1] > 600:
            m_date = re.search(r'\b\d{2}[/-]\d{2}[/-]\d{4}\b', text)
            if m_date:
                invoice_date = m_date.group(0)

    row_groups = []
    for bbox, text in lines_sorted:
        y0 = bbox[1]
        placed = False
        for g in row_groups:
            if abs(g['y'] - y0) < 3.5:
                g['items'].append((bbox[0], text))
                placed = True
                break
        if not placed:
            row_groups.append({'y': y0, 'items': [(bbox[0], text)]})

    for g in row_groups:
        g['items'].sort(key=lambda x: x[0])

    hsn_code = ""
    hsn_idx = -1
    for i, g in enumerate(row_groups):
        for x0, txt in g['items']:
            if re.match(r'^\d{8}$', txt):
                hsn_code = txt
                hsn_idx = i
                break
        if hsn_code:
            break

    first_cat_idx = -1
    if hsn_idx != -1:
        for i in range(hsn_idx + 1, len(row_groups)):
            row_str = " ".join([txt for _, txt in row_groups[i]['items']])
            if re.search(r'\b(PCS|PRS)\s*,', row_str):
                first_cat_idx = i
                break

    desc_lines = []
    if hsn_idx != -1 and first_cat_idx != -1:
        for i in range(hsn_idx + 1, first_cat_idx):
            line_str = " ".join([txt for _, txt in row_groups[i]['items']]).strip()
            if line_str and not line_str.startswith("(Gms)") and not line_str.startswith("NetWt"):
                desc_lines.append(line_str)

    base_description = " ".join(desc_lines).strip()
    groups = []
    current_category = None

    if first_cat_idx != -1:
        for i in range(first_cat_idx, len(row_groups)):
            g = row_groups[i]
            row_str = " ".join([txt for _, txt in g['items']])

            if any(marker in row_str for marker in ["RM KT", "Loss %", "NOTE :", "FOB US$"]):
                break

            if re.search(r'\b(PCS|PRS)\s*,', row_str):
                unit = "PCS" if "PCS" in row_str else "PRS"
                current_category = {
                    'header': row_str,
                    'unit': unit,
                    'has_plus': '+' in row_str,
                    'items': []
                }
                groups.append(current_category)
                continue

            if current_category is not None:
                item_name = None
                numbers = []
                for x0, txt in g['items']:
                    clean_num = txt.replace(',', '')
                    if re.match(r'^-?\d+(\.\d+)?$', clean_num):
                        numbers.append(float(clean_num))
                    else:
                        item_name = txt if item_name is None else f"{item_name} {txt}"

                if item_name and len(numbers) >= 3:
                    if len(numbers) >= 5:
                        net_wt, gross_wt, qty, _, amt = numbers[:5]
                    elif len(numbers) == 4:
                        net_wt, gross_wt, qty, amt = numbers
                    else:
                        net_wt = numbers[0]
                        gross_wt, qty, amt = numbers[0], numbers[1], numbers[2]

                    current_category['items'].append({
                        'name': item_name,
                        'net_wt': net_wt,
                        'gross_wt': gross_wt,
                        'qty': qty,
                        'amount': amt
                    })

    return {
        'invoice_no': invoice_no,
        'invoice_date': invoice_date,
        'hsn_code': hsn_code,
        'base_description': base_description,
        'categories': groups,
        'conv_rate': conv_rate
    }


def consolidate_invoices(all_parsed_docs):
    """Consolidates parsed invoices by HSN, Unit, and KT specifications."""
    consolidated = OrderedDict()
    invoices_list = []
    seen_invoices = set()

    for doc in all_parsed_docs:
        inv_no = doc.get('invoice_no', 'UNKNOWN')
        inv_date = doc.get('invoice_date', '')
        if inv_no not in seen_invoices:
            seen_invoices.add(inv_no)
            invoices_list.append({'invoice_no': inv_no, 'date': inv_date})

        hsn = doc['hsn_code']
        base_desc = doc['base_description']
        conv_rate = doc.get('conv_rate', 1.0)
        found_kts = re.findall(r'\b\d{1,2}KT\b', base_desc, flags=re.IGNORECASE)
        base_prefix = re.sub(r'\s*IN\s+.*$', '', base_desc, flags=re.IGNORECASE).strip()

        for cat in doc['categories']:
            unit = cat['unit']
            header = cat['header']

            group_key = (hsn, unit, header) if cat['has_plus'] else (hsn, unit, "STANDARD")
            if group_key not in consolidated:
                consolidated[group_key] = {
                    'hsn': hsn,
                    'unit': unit,
                    'base_prefix': base_prefix,
                    'kts': set(found_kts),
                    'item_names': [],
                    'net_wt': 0.0,
                    'gross_wt': 0.0,
                    'qty': 0,
                    'amount': 0.0,
                    'amt_inr': 0.0
                }

            group = consolidated[group_key]
            group['kts'].update(found_kts)

            for it in cat['items']:
                if it['name'] not in group['item_names']:
                    group['item_names'].append(it['name'])
                group['net_wt'] += it.get('net_wt', 0.0)
                group['gross_wt'] += it['gross_wt']
                group['qty'] += int(it['qty'])
                group['amount'] += it['amount']
                group['amt_inr'] += round(it['amount'] * conv_rate, 2)

    return consolidated, invoices_list


def generate_excel(consolidated_data, invoices_list):
    """Creates the styled Consolidated Summary Excel file."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Consolidated Summary"

    headers = ["SR", "HSN", "DESCRIPTION", "GrossWt", "NET WT", "QTY", "AMT", "AMT INR"]
    ws.row_dimensions[1].height = 12
    ws.row_dimensions[2].height = 25

    header_font = Font(name="Calibri", size=11, bold=True)
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    current_row = 3
    start_data_row = 3
    data_font = Font(name="Calibri", size=11)
    bold_font = Font(name="Calibri", size=11, bold=True)

    sr = 1
    for key, data in consolidated_data.items():
        ws.cell(row=current_row, column=1, value=None)
        current_row += 1

        items_str = ", ".join(data['item_names'])
        kt_str = f" IN {', '.join(sorted(data['kts']))}" if data.get('kts') else ""
        base_desc = f"{data.get('base_prefix', '')}{kt_str}"
        desc_text = f"{base_desc}-{items_str}-{data['qty']} {data['unit']}"

        c_sr = ws.cell(row=current_row, column=1, value=sr)
        c_sr.alignment = Alignment(horizontal="center")

        c_hsn = ws.cell(row=current_row, column=2, value=data['hsn'])
        c_hsn.alignment = Alignment(horizontal="center")

        ws.cell(row=current_row, column=3, value=desc_text)

        c_wt = ws.cell(row=current_row, column=4, value=round(data['gross_wt'], 3))
        c_wt.font = bold_font
        c_wt.number_format = '0.000'
        c_wt.alignment = Alignment(horizontal="right")

        c_net = ws.cell(row=current_row, column=5, value=round(data['net_wt'], 3))
        c_net.font = bold_font
        c_net.number_format = '0.000'
        c_net.alignment = Alignment(horizontal="right")

        c_qty = ws.cell(row=current_row, column=6, value=data['qty'])
        c_qty.font = data_font
        c_qty.number_format = '#,##0'
        c_qty.alignment = Alignment(horizontal="right")

        c_amt = ws.cell(row=current_row, column=7, value=round(data['amount'], 2))
        c_amt.font = bold_font
        c_amt.number_format = '#,##0.00'
        c_amt.alignment = Alignment(horizontal="right")

        c_inr = ws.cell(row=current_row, column=8, value=round(data['amt_inr'], 2))
        c_inr.font = bold_font
        c_inr.number_format = '#,##0.00'
        c_inr.alignment = Alignment(horizontal="right")

        sr += 1
        current_row += 1

    ws.cell(row=current_row, column=1, value=None)
    current_row += 1

    end_data_row = current_row - 1
    total_lbl = ws.cell(row=current_row, column=3, value="TOTAL")
    total_lbl.font = bold_font
    total_lbl.alignment = Alignment(horizontal="right")

    for col_idx, col_letter, num_fmt in [(4, 'D', '0.000'), (5, 'E', '0.000'), (6, 'F', '#,##0'), (7, 'G', '#,##0.00'), (8, 'H', '#,##0.00')]:
        c = ws.cell(row=current_row, column=col_idx, value=f"=SUM({col_letter}{start_data_row}:{col_letter}{end_data_row})")
        c.font = bold_font
        c.alignment = Alignment(horizontal="right")
        c.number_format = num_fmt

    current_row += 3
    ws.cell(row=current_row, column=2, value="Invoice No.").font = bold_font
    ws.cell(row=current_row, column=3, value="Invoice Date").font = bold_font
    current_row += 1

    for inv in invoices_list:
        c_inv = ws.cell(row=current_row, column=2, value=inv['invoice_no'])
        c_inv.alignment = Alignment(horizontal="center")
        c_dt = ws.cell(row=current_row, column=3, value=inv['date'])
        c_dt.alignment = Alignment(horizontal="center")
        current_row += 1

    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 80
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 16
    ws.column_dimensions['G'].width = 16
    ws.column_dimensions['H'].width = 18

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer