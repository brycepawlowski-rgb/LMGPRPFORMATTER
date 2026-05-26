import os
import io
import re
import zipfile
from datetime import datetime
from flask import Flask, request, send_file, render_template, jsonify
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB limit

HEADER_FILL = "1F3864"
HEADER_FONT_COLOR = "FFFFFF"
ROW1_FILL_ODD = "FFFFFF"
ROW1_FILL_EVEN = "F7F9FC"
DEMAND_FILL = "EEF3FB"
NET_FILL_GRAY = "F2F2F2"
NET_POSITIVE_FILL = "F4B942"
NET_NEGATIVE_FILL = "F4CCCC"
NET_NEGATIVE_FONT = "CC0000"

COL_WIDTHS = {
    1: 16, 2: 26, 3: 8, 4: 22, 5: 30,
    6: 7, 7: 8, 8: 13, 9: 9, 10: 8,
    11: 13, 12: 12, 13: 18, 14: 10,
    15: 13, 16: 13, 17: 13, 18: 13,
    19: 13, 20: 13, 21: 13, 22: 13,
}

def fix_stylesheet(file_bytes):
    """Fix invalid numFmtId='undefined' in xlsx stylesheet."""
    buf = io.BytesIO(file_bytes)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'r') as zin:
        with zipfile.ZipFile(out_buf, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'xl/styles.xml':
                    content = data.decode('utf-8')
                    content = re.sub(r'numFmtId="undefined"', 'numFmtId="0"', content)
                    data = content.encode('utf-8')
                zout.writestr(item, data)
    return out_buf.getvalue()

def make_fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def make_border():
    thin = Side(style='thin', color='D0D0D0')
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def apply_header_cell(cell, value, wrap=True):
    cell.value = value
    cell.font = Font(bold=True, size=9, color=HEADER_FONT_COLOR)
    cell.fill = make_fill(HEADER_FILL)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=wrap)
    cell.border = make_border()

def apply_title_cell(cell, value):
    cell.value = value
    cell.font = Font(bold=True, size=10, color=HEADER_FONT_COLOR)
    cell.fill = make_fill(HEADER_FILL)
    cell.alignment = Alignment(horizontal='left', vertical='center')

def parse_input(wb):
    """Parse flat input format into list of part blocks."""
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []

    # First row is header
    header = rows[0]
    date_headers = list(header[13:])  # Past Due + 8 date cols

    parts = {}
    part_order = []

    DEMAND_TYPES = {
        'Customer Releases': 'cust',
        'Job Demand': 'job',
        'Net Demand Job': 'net_demand_job',
        'Net Demand': 'net_demand',
        'Scheduled': 'scheduled',
        'Net': 'net',
        'Net without Scheduled': 'net_no_sched',
    }

    for row in rows[1:]:
        if not any(v is not None for v in row):
            continue
        part_no = str(row[0]) if row[0] is not None else ''
        demand_type = str(row[11]) if row[11] is not None else ''

        key = DEMAND_TYPES.get(demand_type)
        if not key:
            continue

        if part_no not in parts:
            part_order.append(part_no)
            parts[part_no] = {
                'part_no': part_no,
                'name': str(row[1]) if row[1] is not None else '',
                'std_job_qty': row[2] if row[2] is not None else 0,
                'customer_part': str(row[3]) if row[3] is not None else '',
                'related_parts': str(row[4]) if row[4] is not None else '',
                'lead_time': row[5] if row[5] is not None else 0,
                'min_inv': row[6] if row[6] is not None else 0,
                'max_inv': row[7] if row[7] is not None else 0,
                'inv_wip': row[8] if row[8] is not None else 0,
                'inv_fg': row[9] if row[9] is not None else 0,
                'non_useable_inv': row[10] if row[10] is not None else 0,
            }

        demand_values = list(row[12:])  # 9 values: Past Due + 8 weeks
        parts[part_no][key] = demand_values

    return [parts[p] for p in part_order], date_headers

def format_cell_value(val):
    if val is None:
        return 0
    try:
        return int(val)
    except (ValueError, TypeError):
        return val

def write_output(parts, date_headers, company_name, workcenter):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PRP"

    today = datetime.today().strftime('%-m/%-d/%Y')
    num_date_cols = len(date_headers) if date_headers else 8
    total_cols = 13 + num_date_cols  # A-M + date columns

    # Row 1: Title (merged A1:Vlast)
    last_col_letter = get_column_letter(total_cols)
    title = f"{company_name}  |  PRODUCTION REQUIREMENTS PLANNING (PRP)  |  Workcenter: {workcenter}  |  Window: 8 Weeks  |  {today}"
    ws.merge_cells(f"A1:{last_col_letter}1")
    apply_title_cell(ws['A1'], title)
    ws.row_dimensions[1].height = 21.95

    # Row 2: Headers
    headers = [
        'Part No', 'Name', 'Std Job\nQty', 'Customer Part', 'Related Parts',
        'Lead\nTime', 'Min\nInv', 'Max\nInv', 'Rework\nInventory',
        'Inv\nWIP', 'Inv\nFG', 'Non Useable\nInventory', 'Demand Type', 'Past Due'
    ]
    # Format date headers
    for dh in date_headers:
        if hasattr(dh, 'strftime'):
            headers.append(dh.strftime('%-m/%-d/%Y'))
        else:
            headers.append(str(dh) if dh is not None else '')

    for col_idx, h in enumerate(headers, 1):
        apply_header_cell(ws.cell(row=2, column=col_idx), h)
    ws.row_dimensions[2].height = 39.95

    # Set column widths
    for col_idx, width in COL_WIDTHS.items():
        if col_idx <= total_cols:
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Data rows
    current_row = 3
    for idx, part in enumerate(parts):
        is_even = (idx % 2 == 1)
        base_fill = ROW1_FILL_EVEN if is_even else ROW1_FILL_ODD

        cust_vals = part.get('cust', [0] * (num_date_cols + 1))
        net_demand_vals = part.get('net_demand', [0] * (num_date_cols + 1))
        scheduled_vals = part.get('scheduled', [0] * (num_date_cols + 1))
        net_vals = part.get('net', [0] * (num_date_cols + 1))

        # Ensure we have enough values
        def pad(lst, n):
            lst = [format_cell_value(v) for v in lst]
            return lst + [0] * (n - len(lst))

        n = num_date_cols + 1
        cust_vals = pad(cust_vals, n)
        net_demand_vals = pad(net_demand_vals, n)
        scheduled_vals = pad(scheduled_vals, n)
        net_vals = pad(net_vals, n)

        part_info = [
            part['part_no'], part['name'],
            format_cell_value(part.get('std_job_qty', 0)),
            part['customer_part'], part['related_parts'],
            format_cell_value(part.get('lead_time', 0)),
            format_cell_value(part.get('min_inv', 0)),
            format_cell_value(part.get('max_inv', 0)),
            0,  # Rework Inventory - not in source
            format_cell_value(part.get('inv_wip', 0)),
            format_cell_value(part.get('inv_fg', 0)),
            format_cell_value(part.get('non_useable_inv', 0)),
        ]

        part_row_start = current_row
        MERGE_COLS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]  # A-L

        # --- Row 1: Customer Releases ---
        for col_idx, val in enumerate(part_info, 1):
            cell = ws.cell(row=current_row, column=col_idx)
            if col_idx == 1:
                cell.font = Font(bold=True, size=9, color="000000")
                cell.alignment = Alignment(horizontal='left', vertical='top')
                cell.fill = make_fill(base_fill)
            elif col_idx in [2, 4, 5]:
                cell.font = Font(bold=False, size=9, color="000000")
                cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
                cell.fill = make_fill(base_fill)
            else:
                cell.font = Font(bold=False, size=9, color="000000")
                cell.alignment = Alignment(horizontal='right', vertical='center')
                cell.fill = make_fill(base_fill)
            cell.value = val if str(val) != 'nan' else ''
            cell.border = make_border()

        # M: Demand Type
        m_cell = ws.cell(row=current_row, column=13)
        m_cell.value = 'Customer Releases'
        m_cell.font = Font(size=9)
        m_cell.fill = make_fill(DEMAND_FILL)
        m_cell.alignment = Alignment(horizontal='left', vertical='center')
        m_cell.border = make_border()
        # Demand values
        for j, v in enumerate(cust_vals):
            cell = ws.cell(row=current_row, column=14 + j)
            cell.value = v
            cell.font = Font(size=9, color="000000")
            cell.fill = make_fill(DEMAND_FILL)
            cell.alignment = Alignment(horizontal='right', vertical='center')
            cell.border = make_border()
        ws.row_dimensions[current_row].height = 42.0
        current_row += 1

        # --- Row 2: Net Demand ---
        for col_idx in MERGE_COLS:
            cell = ws.cell(row=current_row, column=col_idx)
            cell.fill = make_fill(base_fill)
            cell.border = make_border()

        m_cell = ws.cell(row=current_row, column=13)
        m_cell.value = 'Net Demand'
        m_cell.font = Font(size=9)
        m_cell.fill = make_fill("FFFFFF")
        m_cell.alignment = Alignment(horizontal='left', vertical='center')
        m_cell.border = make_border()
        for j, v in enumerate(net_demand_vals):
            cell = ws.cell(row=current_row, column=14 + j)
            cell.value = v
            cell.font = Font(size=9, color="000000")
            cell.fill = make_fill("FFFFFF")
            cell.alignment = Alignment(horizontal='right', vertical='center')
            cell.border = make_border()
        ws.row_dimensions[current_row].height = 15.0
        current_row += 1

        # --- Row 3: Scheduled ---
        for col_idx in MERGE_COLS:
            cell = ws.cell(row=current_row, column=col_idx)
            cell.fill = make_fill(base_fill)
            cell.border = make_border()

        m_cell = ws.cell(row=current_row, column=13)
        m_cell.value = 'Scheduled'
        m_cell.font = Font(size=9)
        m_cell.fill = make_fill("FFFFFF")
        m_cell.alignment = Alignment(horizontal='left', vertical='center')
        m_cell.border = make_border()
        for j, v in enumerate(scheduled_vals):
            cell = ws.cell(row=current_row, column=14 + j)
            cell.value = v
            cell.font = Font(size=9, color="000000")
            cell.fill = make_fill("FFFFFF")
            cell.alignment = Alignment(horizontal='right', vertical='center')
            cell.border = make_border()
        ws.row_dimensions[current_row].height = 15.0
        current_row += 1

        # --- Row 4: Net (bold, color-coded) ---
        for col_idx in MERGE_COLS:
            cell = ws.cell(row=current_row, column=col_idx)
            cell.fill = make_fill(NET_FILL_GRAY)
            cell.border = make_border()

        m_cell = ws.cell(row=current_row, column=13)
        m_cell.value = 'Net'
        m_cell.font = Font(bold=True, size=9)
        m_cell.fill = make_fill(NET_FILL_GRAY)
        m_cell.alignment = Alignment(horizontal='left', vertical='center')
        m_cell.border = make_border()
        for j, v in enumerate(net_vals):
            cell = ws.cell(row=current_row, column=14 + j)
            cell.value = v
            cell.alignment = Alignment(horizontal='right', vertical='center')
            cell.border = make_border()
            try:
                num = float(v) if v is not None else 0
            except (ValueError, TypeError):
                num = 0
            if num >= 0:
                cell.font = Font(bold=True, size=9, color="000000")
                cell.fill = make_fill(NET_POSITIVE_FILL)
            else:
                cell.font = Font(bold=True, size=9, color=NET_NEGATIVE_FONT)
                cell.fill = make_fill(NET_NEGATIVE_FILL)
        ws.row_dimensions[current_row].height = 15.0
        current_row += 1

        # Merge A-L across all 4 rows for part info columns
        for col_idx in MERGE_COLS:
            col_letter = get_column_letter(col_idx)
            ws.merge_cells(f"{col_letter}{part_row_start}:{col_letter}{part_row_start + 3}")

    # Freeze row 2
    ws.freeze_panes = 'A3'

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/format', methods=['POST'])
def format_file():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']
    company_name = request.form.get('company_name', 'Company Name').strip()
    workcenter = request.form.get('workcenter', 'Workcenter').strip()

    if not file.filename:
        return jsonify({'error': 'No file selected'}), 400

    try:
        file_bytes = file.read()
        fixed_bytes = fix_stylesheet(file_bytes)
        wb = openpyxl.load_workbook(io.BytesIO(fixed_bytes))
        parts, date_headers = parse_input(wb)

        if not parts:
            return jsonify({'error': 'No data found in the uploaded file. Please check the format.'}), 400

        output = write_output(parts, date_headers, company_name, workcenter)

        safe_company = re.sub(r'[^a-zA-Z0-9_\- ]', '', company_name).replace(' ', '_')
        filename = f"{safe_company}_PRP_{datetime.today().strftime('%Y-%m-%d')}.xlsx"

        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        return jsonify({'error': f'Processing error: {str(e)}'}), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
