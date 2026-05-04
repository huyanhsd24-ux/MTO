#!/usr/bin/env python3
"""
mto2xlsx.py - Chuyen doi file CSV MTO sang Excel dinh dang chuan
Su dung: python mto2xlsx.py input.csv [output.xlsx]
"""
import sys, os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SUBSEC_ORDER = ['PIPE','FITTINGS','FLANGES','GASKETS','BOLTS',
                'VALVES / IN-LINE ITEMS','INSTRUMENTS','SUPPORTS','OTHERS']


C_TITLE_FONT = "001F4E79"
C_HDR_BG     = "001F4E79"
C_HDR_FG     = "00FFFFFF"
C_LINE_BG    = "00D9E1F2"
C_FAB_BG     = "002E75B6"
C_EREC_BG    = "0070AD47"
C_SUB_BG     = "005B9BD5"
C_ALT_BG     = "00EBF3FB"
C_FOOTER_FG  = "00808080"

def make_border():
    s = Side(style='thin', color='00BFBFBF')
    return Border(left=s, right=s, top=s, bottom=s)

def style(cell, bold=False, size=9, fc=None, bg=None, h='left', v='center', wrap=False, indent=0):
    cell.font = Font(name='Arial', bold=bold, size=size, color=fc if fc else '00000000')
    if bg and bg != '00000000':
        cell.fill = PatternFill('solid', start_color=bg)
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)
    cell.border = make_border()

def convert(csv_path, xlsx_path):
    import csv
    rows = []
    with open(csv_path, 'r', encoding='utf-8-sig', errors='replace') as f:
        for r in csv.reader(f):
            rows.append(r)

    if not rows:
        print("CSV trong!")
        return

    data = rows[1:]
    line_no = data[0][0] if data else "UNKNOWN"

    fab_items, erec_items = [], []
    for r in data:
        if len(r) < 6: continue
        ln, pt, desc, size, qty, unit = r[0], r[1], r[2], r[3], r[4], r[5]
        sec    = r[6] if len(r) > 6 else ""
        subsec = r[7] if len(r) > 7 else "OTHERS"
        item = (pt, desc, size, qty, unit, subsec)
        if "ERECTION" in sec.upper():
            erec_items.append(item)
        else:
            fab_items.append(item)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MTO"

    for col, w in zip(['A','B','C','D','E','F'], [7, 65, 16, 8, 8, 22]):
        ws.column_dimensions[col].width = w

    row = 1

    # Title
    ws.merge_cells(f'A{row}:F{row}')
    c = ws.cell(row=row, column=1, value='MATERIAL TAKE-OFF (MTO)')
    style(c, bold=True, size=13, fc=C_TITLE_FONT, h='center')
    ws.row_dimensions[row].height = 22
    row += 1

    # Line Number
    ws.merge_cells(f'A{row}:F{row}')
    c = ws.cell(row=row, column=1, value=f'LINE NUMBER:  {line_no}')
    style(c, bold=True, size=10, bg=C_LINE_BG, h='left', wrap=True)
    ws.row_dimensions[row].height = 16
    row += 1

    # Headers
    for j, (lbl, ha) in enumerate(zip(
        ['PT NO','COMPONENT DESCRIPTION','NOM. SIZE (MM/INCH)','QTY','UNIT','SECTION'],
        ['center','center','center','center','center','center']), 1):
        c = ws.cell(row=row, column=j, value=lbl)
        style(c, bold=True, size=10, fc=C_HDR_FG, bg=C_HDR_BG, h=ha, wrap=True)
    ws.row_dimensions[row].height = 30
    row += 1

    def write_section_header(label, bg):
        nonlocal row
        ws.merge_cells(f'A{row}:F{row}')
        c = ws.cell(row=row, column=1, value=label)
        style(c, bold=True, size=10, fc=C_HDR_FG, bg=bg, h='center', wrap=True)
        ws.row_dimensions[row].height = 16
        row += 1

    def write_subsection(label):
        nonlocal row
        ws.merge_cells(f'A{row}:F{row}')
        c = ws.cell(row=row, column=1, value=label)
        style(c, bold=True, size=9, fc=C_HDR_FG, bg=C_SUB_BG, h='left', indent=1)
        ws.row_dimensions[row].height = 14
        row += 1

    def write_items(items, sec_label):
        nonlocal row
        # Giu nguyen thu tu PT No tu ban ve
        # Chi them sub-section header khi subsec thay doi
        alt = False
        current_subsec = None
        for item in items:
            pt, desc, size, qty, unit, subsec = item
            if subsec != current_subsec:
                write_subsection(subsec)
                current_subsec = subsec
                alt = False
            bg = C_ALT_BG if alt else None
            row_h = max(14, min(-(-len(desc or '') // 62) * 14, 60))
            ws.row_dimensions[row].height = row_h
            for j, (v, ha) in enumerate(zip(
                [pt, desc, size, qty, unit, sec_label],
                ['center','left','center','center','center','center']), 1):
                c = ws.cell(row=row, column=j, value=v)
                style(c, size=9, bg=bg, h=ha, v='center', wrap=True)
            row += 1
            alt = not alt

    write_section_header('FABRICATION MATERIALS', C_FAB_BG)
    write_items(fab_items, 'FABRICATION')

    if erec_items:
        write_section_header('ERECTION MATERIALS', C_EREC_BG)
        write_items(erec_items, 'ERECTION')

    ws.freeze_panes = 'A4'

    ws.row_dimensions[row].height = 6
    row += 1
    ws.merge_cells(f'A{row}:F{row}')
    fname_base = os.path.basename(csv_path).replace('.csv','').replace('.CSV','')
    c = ws.cell(row=row, column=1,
                value=f'Drawing: {fname_base}  |  Auto-generated by ExportMTO_Universal.lsp')
    c.font = Font(name='Arial', size=8, italic=True, color=C_FOOTER_FG)
    c.alignment = Alignment(horizontal='left', vertical='center')

    wb.save(xlsx_path)
    print(f"Saved: {xlsx_path}")
    print(f"  FAB: {len(fab_items)} items, EREC: {len(erec_items)} items")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python mto2xlsx.py input.csv [output.xlsx]")
        sys.exit(1)
    csv_in = sys.argv[1]
    xlsx_out = sys.argv[2] if len(sys.argv) >= 3 else csv_in.rsplit('.', 1)[0] + '.xlsx'
    convert(csv_in, xlsx_out)
