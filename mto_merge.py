#!/usr/bin/env python3
"""
mto_merge.py - Gop nhieu file MTO (xlsx hoac csv) thanh 1 file Excel tong hop
- Doc file xlsx (dinh dang MTO chuan) hoac csv
- Gop cac dong co cung DESCRIPTION + SIZE + UNIT -> cong don QTY
- Xuat: sheet SUMMARY (tong hop) + moi Line Number 1 sheet rieng
Su dung: python mto_merge.py file1.xlsx file2.xlsx ...
         Hoac double-click de chon file
"""
import sys, os, re
from collections import OrderedDict
from functools import lru_cache
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SUBSEC_ORDER = ['PIPE','FITTINGS','FLANGES','GASKETS','BOLTS',
                'VALVES / IN-LINE ITEMS','INSTRUMENTS','SUPPORTS','OTHERS']
# O(1) sort-key lookup (replaces SUBSEC_ORDER.index in hot loops)
_SUBSEC_IDX = {s: i for i, s in enumerate(SUBSEC_ORDER)}

# Desc leading with a bolt-material -> BOLTS even if "FLANGE" appears later.
# e.g. "STUD BOLT 2 NUTS, ..., WELDNECK FLANGE, ..." is a BOLT item.
_RE_BOLT_HEAD = re.compile(
    r'^(STUDBOLT[S]?|STUD\s+BOLT[S]?|STUD[S]?\b(?!\s*END)|'
    r'BOLT[S]?\b|HEX\s*BOLT[S]?|HEXAGON[AL]*\s*BOLT[S]?|MACHINE\s+BOLT[S]?|'
    r'EYE\s+BOLT[S]?|HOOK\s+BOLT[S]?|ANCHOR\s+BOLT[S]?|'
    r'NUT[S]?\b|HEX\s*NUT[S]?|LOCK\s*NUT[S]?|'
    r'WASHER[S]?\b|LOCK\s+WASHER[S]?|'
    r'SCREW[S]?\b|CAP\s+SCREW[S]?|SET\s+SCREW[S]?|'
    r'THREADED\s+ROD[S]?|FASTENER[S]?)(?![A-Z])'
)
# Desc starting with a clamp/support word -> SUPPORTS (priority over FLANGE).
# e.g. "U-CLAMP WELDNECK FLANGE, ..." is a clamp for a flange, not a flange.
_RE_SUP_HEAD = re.compile(
    r'^(U[-\s]?CLAMP|U[-\s]?BOLT|U[-\s]?BRACKET|C[-\s]?CLAMP|'
    r'PIPE\s+(CLAMP|SHOE|SUPPORT|HANGER|GUIDE|ANCHOR|RACK)|'
    r'SHOE|SUPPORT|DUMMY|TRUNNION|LUG|SNUBBER|STRUT|SADDLE|'
    r'CLAMP|HANGER|BRACKET|TRAPEZE|CLEVIS|TURNBUCKLE|CRADLE|'
    r'SPRING\s+(CAN|HANGER|SUPPORT)|CONSTANT\s+HANGER|'
    r'VARIABLE\s+(HANGER|SPRING)|SWAY\s+BRACE|RISER\s+CLAMP|'
    r'BEAM\s+CLAMP|ROD\s+HANGER|WEAR\s+(PAD|PLATE)|'
    r'REINFORCING\s+PAD|REINFORCEMENT\s+PAD|RE[-\s]?PAD|REPAD|'
    r'[LUTCIHZ][-\s]+SHAPE|T[-\s]+POST|PORTAL|'
    r'STRUCTURAL\s+SUPPORT|STEEL\s+STRUCTURE|'
    r'GUSSET|STIFFENER|BASE\s+PLATE|'
    r'SINGLE\s+BRACKET|SINGGLE\s+BRACKET|DOUBLE\s+BRACKET)\b'
)
# Support words reachable anywhere in description (typos / alt forms).
_RE_SUP_WB = re.compile(
    r'\bBRACKET[S]?\b|\bREINFORCING\s+PAD\b|\bREINFORCEMENT\s+PAD\b|'
    r'\bRE[-\s]?PAD\b|\bWEAR\s+(PAD|PLATE)\b|'
    r'\b[LUTCIHZ][-\s]+SHAPE\b|\bT[-\s]+POST\b|'
    r'\bSTRUCTURAL\s+SUPPORT\b|\bSTEEL\s+STRUCTURE\b|'
    r'\bBASE\s+PLATE\b|\bGUSSET\s+PLATE\b|\bSTIFFENER\b'
)


# ---- Mau sac ----
C_HDR_BG  = "001F4E79"; C_HDR_FG  = "00FFFFFF"
C_LINE_BG = "00D9E1F2"; C_FAB_BG  = "002E75B6"
C_EREC_BG = "0070AD47"; C_SUB_BG  = "005B9BD5"
C_ALT_BG  = "00EBF3FB"; C_FOOT_FG = "00808080"
C_TITLE   = "001F4E79"

# Cached style objects: build each unique (Font / PatternFill / Alignment / Border)
# only once and reuse the SAME instance. openpyxl's internal style-dedupe then
# fast-paths via identity instead of deep __eq__/__hash__ walks -> 10-20x faster.
_SIDE = Side(style='thin', color='00BFBFBF')
_BDR  = Border(left=_SIDE, right=_SIDE, top=_SIDE, bottom=_SIDE)

@lru_cache(maxsize=256)
def _font(bold, sz, fc):
    return Font(name='Arial', bold=bold, size=sz, color=fc or '00000000')

@lru_cache(maxsize=64)
def _fill(bg):
    return PatternFill('solid', start_color=bg)

@lru_cache(maxsize=128)
def _align(h, wrap, indent):
    return Alignment(horizontal=h, vertical='center', wrap_text=wrap, indent=indent)

def bdr():
    return _BDR

def st(cell, bold=False, sz=9, fc=None, bg=None, h='left', wrap=False, indent=0):
    cell.font = _font(bold, sz, fc)
    if bg and bg != '00000000':
        cell.fill = _fill(bg)
    cell.alignment = _align(h, wrap, indent)
    cell.border = _BDR

# ================================================================
# DOC FILE
# ================================================================
@lru_cache(maxsize=8192)
def get_subsec(desc):
    du = desc.upper()
    # PIPE
    _PIPE_EXCL_MR = ['PIPE SHOE','PIPE SUPPORT','PIPE CLAMP','PIPE GUIDE',
                     'PIPE HANGER','PIPE ANCHOR','PIPE RACK','PIPE BRACKET',
                     'PIPE SLEEVE','PIPE CRADLE','PIPE CAP']
    if du.startswith('PIPE ') and not any(k in du for k in _PIPE_EXCL_MR):
        return 'PIPE'
    # PIPE when leading modifier is a pipe-making method (e.g. "SEAMLESS, PIPE, ...")
    if re.match(r'^(SEAMLESS|SMLS|ERW|EFW|HFW|LSAW|SSAW|SAW|WELDED|DRAWN|'
                r'CENTRIFUGAL|CAST|FORGED)[,\s]+PIPE\b', du):
        return 'PIPE'
    # QUICK COUPLING / COUPLING at start -> FITTINGS (before FLANGE check)
    if re.match(r'^(QUICK\s+COUPLING|(HALF\s+|FULL\s+)?COUPLING|UNION)\b', du):
        return 'FITTINGS'
    # BUTTERFLY valve abbreviated (BUT WAF / BUT LP WAF) -> VALVES
    if re.match(r'^(BUT|BUTTERFLY)[,\s]+(VALVE|LP|LUG|WAF|WAFER|GEAR|LEVER|'
                r'HP|MP|DISC|CL|CLASS|EN|API|ASME|ANSI|MSS|150|300|600|900)\b', du):
        return 'VALVES / IN-LINE ITEMS'
    # Valve type at start without literal "VALVE" (e.g. "GATE FM END RP, MSS SP-80,
    # ... UNION BONNET, ... HANDWHEEL") -> VALVES. Priority before FITTINGS.
    if re.match(r'^(GATE|GLOBE|CHECK|BALL|PLUG|NEEDLE|DIAPHRAGM|ANGLE|'
                r'PISTON|PINCH|KNIFE|SLIDE|FOOT|NON[\s\-]?RETURN|'
                r'SWING\s+CHECK|LIFT\s+CHECK|WAFER\s+CHECK|DUAL\s+PLATE|'
                r'SAFETY\s+RELIEF|PRESSURE\s+RELIEF|BREATHER)\b', du):
        if re.search(r'\b(MSS\s*SP|API\s*\d|ASME\s*B16\.34|B16\-34|'
                     r'BONNET|WEDGE|TRIM|STEM|DISC|SEAT|'
                     r'LEVER|HANDWHEEL|GEAR\s+OPERAT|HAND\s+WHEEL|'
                     r'PACK(?:ING|ED)?\s*[:\s]|'
                     r'150\s*LBS|300\s*LBS|600\s*LBS|900\s*LBS|'
                     r'CL\.?\s*\d{3}|CLASS\s*\d{3}|VALVE)\b', du):
            return 'VALVES / IN-LINE ITEMS'
    # VALVE
    if any(k in du for k in ['VALVE','PSV','PRV','RELIEF']):
        return 'VALVES / IN-LINE ITEMS'
    # INSTRUMENTS
    if any(k in du for k in ['INSTRUMENT','PRESSURE GAUGE','TEMPERATURE','FLOW METER',
                               'LEVEL GAUGE','TRANSMITTER','INDICATOR','CORROSION PROBE',
                               'SAMPLING','BY INST.','BY MECH.','AIR CHAMBER',
                               'ORIFICE','FLOW ELEMENT','CONTROL VALVE']):
        return 'INSTRUMENTS'
    # FITTINGS (use word-boundary for TEE/CAP to catch "TEE," / "CAP,")
    if any(k in du for k in ['ELBOW','REDUCER','OLET','SOCKOLET',
                               'WELDOLET','COUPLING','UNION',
                               'SWAGE','NIPPLE','PLUG','NIPOFLANGE','NIPO',
                               'STUB END','STUB-END','CONCENTRIC','ECCENTRIC']):
        return 'FITTINGS'
    if re.search(r'\bTEE\b|\bCAP\b', du) and 'CAP SCREW' not in du:
        return 'FITTINGS'
    # Backward compatible
    if any(k in du for k in ['PIPE;SEAMLESS','PIPE;ERW','PIPE;WELDED']): return 'PIPE'
    if any(k in du for k in ['ELBOW;','TEE;','REDUCER;','OLET;']): return 'FITTINGS'
    # BOLTS (priority): desc starting with a bolt-material -> BOLTS even if
    # "FLANGE" appears later (e.g. "STUD BOLT ..., WELDNECK FLANGE, ...").
    # U-BOLT excluded -> SUPPORTS (handled in SUPPORT priority below).
    # Also accepts "PIPE (GUIDE|CLAMP|SHOE|SUPPORT|HANGER|ANCHOR)" prefix
    # (e.g. "PIPE GUIDE STUD BOLT 2 NUTS, A193 B7, ...").
    _db = re.sub(r'^PIPE\s+(GUIDE|CLAMP|SHOE|SUPPORT|HANGER|ANCHOR|RACK)\s+', '', du)
    if _RE_BOLT_HEAD.match(_db) and 'U-BOLT' not in du and 'U BOLT' not in du:
        return 'BOLTS'
    # SUPPORTS (priority): desc starting with a clamp/support word -> SUPPORTS
    # even if "FLANGE" appears later (e.g. "U-CLAMP WELDNECK FLANGE, ...").
    # Also catch structural words (BRACKET / REINFORCING PAD / L-SHAPE / ...)
    # anywhere in description to handle typos like "SINGGLE BRACKET".
    if _RE_SUP_HEAD.match(du) or _RE_SUP_WB.search(du):
        return 'SUPPORTS'
    # GASKETS (priority): desc leading with GKT/GASKET -> GASKETS even if
    # "FLANGE" appears later in the mating reference text.
    if re.match(r'^(GASKET[S]?|GKT[S]?|NON[\s\-]?METAL\s+(FLAT\s+)?GKT|'
                r'FLAT\s+GKT|SPIRAL\s+WOUND|RING\s+JOINT)\b', du):
        return 'GASKETS'
    # FLANGES
    if 'FLANGE' in du: return 'FLANGES'
    # GASKETS
    if 'GASKET' in du or 'GKT' in du: return 'GASKETS'
    # SUPPORTS fallback (U-BOLT / GUIDE / HANGER / etc. anywhere) — must run
    # before the generic BOLT/STUD/NUT fallback so "GRIPPED U-BOLT" -> SUPPORTS.
    if any(k in du for k in ['PIPE SHOE','GUIDE FOR','GUIDE ON','GUIDE;','GUIDE WITH',
                               'HOLD DOWN','LINE STOP','PROTECTION SHIELD',
                               'T-POST','PORTAL','L-TYPE',
                               'SPRING SUPPORT','ANCHOR','U-BOLT','U BOLT',
                               'UNISTRUT','TRAPEZE','CLEAT','DUMMY LEG','SADDLE',
                               'HANGER','TRUNNION','BRACKET',
                               'SP24','SP42','SB0','SB1','SB2','GT2','GL2',
                               'GH2','CS0','WS1','WS0']):
        return 'SUPPORTS'
    if re.search(r'\bGUIDE\b|\bCLAMP\b|\bSHOE\b', du):
        return 'SUPPORTS'
    # BOLTS fallback
    if any(k in du for k in ['BOLT','STUD','NUT']): return 'BOLTS'
    return 'OTHERS'

def read_xlsx(filepath):
    """Doc file xlsx dinh dang MTO chuan"""
    items = []
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active

    line_no = 'UNKNOWN'
    current_sec = ''
    current_subsec = ''

    for row in ws.iter_rows(values_only=True):
        if not any(v for v in row): continue
        a = str(row[0]).strip() if row[0] else ''
        b = str(row[1]).strip() if row[1] else ''

        # Line number
        if 'LINE NUMBER:' in a:
            line_no = a.replace('LINE NUMBER:', '').replace('LINE NUMBER :', '').strip()
            continue
        # Section headers
        if a in ('FABRICATION MATERIALS','ERECTION MATERIALS'):
            current_sec = a; continue
        # Sub-section headers (merge cell, chi co col A)
        if a and not b and row[1] is None and a not in (
            'MATERIAL TAKE-OFF (MTO)','PT NO','NOM. SIZE (MM/INCH)') and not a.startswith('Drawing'):
            if a in ('PIPE','FITTINGS','FLANGES','GASKETS','BOLTS',
                     'VALVES / IN-LINE ITEMS','SUPPORTS','OTHERS'):
                current_subsec = a; continue
        # Data rows: col A = so, col B = desc
        if b and a and a not in ('PT NO','COMPONENT DESCRIPTION'):
            try:
                int(a)  # PT No phai la so
                desc  = b
                size  = str(row[2]).strip() if row[2] else ''
                qty   = str(row[3]).strip() if row[3] else ''
                unit  = str(row[4]).strip() if row[4] else ''
                sec   = current_sec
                sub   = current_subsec if current_subsec else get_subsec(desc)
                items.append({
                    'line': line_no, 'pt': a, 'desc': desc,
                    'size': size, 'qty_raw': qty, 'unit': unit,
                    'section': sec, 'subsec': sub,
                    'source': os.path.basename(filepath)
                })
            except ValueError:
                pass
    return items

def read_csv(filepath):
    import csv
    items = []
    with open(filepath, 'r', encoding='utf-8-sig', errors='replace') as f:
        for row in csv.DictReader(f):
            desc = row.get('COMPONENT DESCRIPTION','').strip()
            items.append({
                'line':    row.get('LINE NUMBER','').strip(),
                'pt':      row.get('PT NO','').strip(),
                'desc':    desc,
                'size':    row.get('NOM. SIZE (MM/INCH)','').strip(),
                'qty_raw': row.get('QTY','').strip(),
                'unit':    row.get('UNIT','').strip(),
                'section': row.get('SECTION','').strip(),
                'subsec':  row.get('SUB-SECTION','') or get_subsec(desc),
                'source':  os.path.basename(filepath)
            })
    return items

def read_file(filepath):
    ext = os.path.splitext(filepath)[1].lower()
    if ext in ('.xlsx','.xls','.xlsm'):
        return read_xlsx(filepath)
    else:
        return read_csv(filepath)

# ================================================================
# GOP DU LIEU
# ================================================================
_RE_QTY = re.compile(r'[0-9\.]+')

def parse_qty(s):
    m = _RE_QTY.search(str(s))
    return float(m.group()) if m else 0.0

def fmt_qty(val, unit):
    # QTY chi la so, chu M hien thi o cot UNIT
    if val == int(val): return str(int(val))
    return f"{val:.3f}".rstrip('0').rstrip('.')

def _desc_merge_key(desc):
    """FIX 2025: bo TAT CA separator (whitespace,',./-:') -> merge khong nhay cam typo separator.
    Vd: 'S-20, 150 LBS' va 'S-20 150 LBS' merge ok."""
    d = desc.upper()
    d = re.sub(r',?\s*\bID\s*NO\.?:?\s*\S+', '', d, flags=re.I)
    d = re.sub(r'[\s,\-/:.]+', '', d)
    return d.strip()

def merge_items(all_items):
    """Gop theo KEY = (desc_normalized, size, unit, section, subsec) -> cong QTY.
    FIX 2025: dung _desc_merge_key de chuan hoa typo (vd thieu dau phay) -> merge dung."""
    merged = OrderedDict()
    for item in all_items:
        key = (_desc_merge_key(item['desc']), item['size'], item['unit'],
               item['section'], item['subsec'])
        if key not in merged:
            merged[key] = {
                'desc': item['desc'], 'size': item['size'],
                'unit': item['unit'], 'section': item['section'],
                'subsec': item['subsec'], 'qty': 0.0,
                'lines': [], 'qty_raw': item.get('qty_raw', item.get('qty','')),
                'item_code': item.get('item_code','')
            }
        merged[key]['qty'] += parse_qty(item['qty_raw'])
        if item['line'] not in merged[key]['lines']:
            merged[key]['lines'].append(item['line'])
    return list(merged.values())

# ================================================================
# VIET EXCEL
# ================================================================
def sec_hdr(ws, row, label, bg, nc=7):
    ws.merge_cells(f'A{row}:{chr(64+nc)}{row}')
    c = ws.cell(row=row, column=1, value=label)
    st(c, bold=True, sz=10, fc=C_HDR_FG, bg=bg, h='center')
    ws.row_dimensions[row].height = 16
    return row + 1

def sub_hdr(ws, row, label, nc=7):
    ws.merge_cells(f'A{row}:{chr(64+nc)}{row}')
    c = ws.cell(row=row, column=1, value=label)
    st(c, bold=True, sz=9, fc=C_HDR_FG, bg=C_SUB_BG, h='left', indent=1)
    ws.row_dimensions[row].height = 14
    return row + 1

def write_summary(wb, merged, source_files):
    ws = wb.create_sheet("SUMMARY", 0)
    for col, w in zip('ABCDEFGH', [7, 62, 16, 10, 8, 22, 20, 32]):
        ws.column_dimensions[col].width = w

    row = 1
    # Title
    ws.merge_cells(f'A{row}:G{row}')
    c = ws.cell(row=row, column=1, value='MATERIAL TAKE-OFF - TONG HOP')
    st(c, bold=True, sz=13, fc=C_TITLE, h='center')
    ws.row_dimensions[row].height = 24; row += 1

    # Nguon
    names = ', '.join(os.path.splitext(os.path.basename(f))[0] for f in source_files)
    ws.merge_cells(f'A{row}:G{row}')
    _src_txt = f'Tong hop tu {len(source_files)} ban ve: {names}'
    c = ws.cell(row=row, column=1, value=_src_txt)
    st(c, sz=9, bg=C_LINE_BG, h='left', wrap=True)
    ws.row_dimensions[row].height = max(16, min(-(-len(_src_txt) // 80) * 14, 80)); row += 1

    # Header
    for j,(h,a) in enumerate(zip(
        ['NO.','COMPONENT DESCRIPTION','NOM. SIZE (MM/INCH)','QTY','UNIT','SECTION','ITEM CODE','LINE NUMBERS'],
        ['center','center','center','center','center','center','center','center']), 1):
        c = ws.cell(row=row, column=j, value=h)
        st(c, bold=True, sz=10, fc=C_HDR_FG, bg=C_HDR_BG, h=a, wrap=True)
    ws.row_dimensions[row].height = 30; row += 1

    fab  = [i for i in merged if 'ERECTION' not in i['section'].upper()]
    erec = [i for i in merged if 'ERECTION' in i['section'].upper()]

    def write_group(items, label, bg):
        nonlocal row
        if not items: return
        row = sec_hdr(ws, row, label, bg)
        sec_short = 'FABRICATION' if 'FABRICATION' in label else 'ERECTION'
        alt = False; cur_sub = None; no = 1
        for item in sorted(items, key=lambda i: _SUBSEC_IDX.get(i['subsec'], 99)):
            if item['subsec'] != cur_sub:
                row = sub_hdr(ws, row, item['subsec'])
                cur_sub = item['subsec']; alt = False
            bg2 = C_ALT_BG if alt else None
            qty_str = fmt_qty(item['qty'], item['unit'])
            lines_str = ' | '.join(item['lines'])
            ws.row_dimensions[row].height = max(14,min(-(-len(item['desc'])//62)*14,80))
            for j,(v,a) in enumerate(zip(
                [str(no), item['desc'], item['size'], qty_str,
                 item['unit'], sec_short,
                 item.get('item_code',''), lines_str],
                ['center','left','center','center','center','center','left','left']), 1):
                c = ws.cell(row=row, column=j, value=v)
                st(c, sz=9, bg=bg2, h=a, wrap=True)
            row += 1; no += 1; alt = not alt

    write_group(fab,  'FABRICATION MATERIALS', C_FAB_BG)
    write_group(erec, 'ERECTION MATERIALS',    C_EREC_BG)

    # Footer
    ws.row_dimensions[row].height = 6; row += 1
    ws.merge_cells(f'A{row}:G{row}')
    c = ws.cell(row=row, column=1,
        value=f'Tong cong: {len(merged)} loai vat lieu | Auto-generated by mto_merge.py')
    c.font = Font(name='Arial', size=8, italic=True, color=C_FOOT_FG)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.freeze_panes = 'A4'

def write_detail(wb, items, line_no):
    name = re.sub(r'[\\/:*?\[\]]', '-', line_no)[:31] or 'Unknown'
    ws = wb.create_sheet(name)
    for col, w in zip('ABCDEF', [7, 62, 16, 10, 8, 22]):
        ws.column_dimensions[col].width = w

    row = 1
    ws.merge_cells(f'A{row}:F{row}')
    c = ws.cell(row=row, column=1, value='MATERIAL TAKE-OFF (MTO)')
    st(c, bold=True, sz=13, fc=C_TITLE, h='center')
    ws.row_dimensions[row].height = 24; row += 1

    ws.merge_cells(f'A{row}:F{row}')
    c = ws.cell(row=row, column=1, value=f'LINE NUMBER:  {line_no}')
    st(c, bold=True, sz=10, bg=C_LINE_BG, h='left', wrap=True)
    ws.row_dimensions[row].height = 16; row += 1

    for j,(h,a) in enumerate(zip(
        ['PT NO','COMPONENT DESCRIPTION','NOM. SIZE (MM/INCH)','QTY','UNIT','SECTION','ITEM CODE'],
        ['center','center','center','center','center','center']), 1):
        c = ws.cell(row=row, column=j, value=h)
        st(c, bold=True, sz=10, fc=C_HDR_FG, bg=C_HDR_BG, h=a, wrap=True)
    ws.row_dimensions[row].height = 30; row += 1

    fab  = [i for i in items if 'ERECTION' not in i['section'].upper()]
    erec = [i for i in items if 'ERECTION' in i['section'].upper()]

    def write_group(grp, label, bg):
        nonlocal row
        if not grp: return
        row = sec_hdr(ws, row, label, bg, nc=6)
        alt = False; cur_sub = None
        for item in grp:
            if item['subsec'] != cur_sub:
                row = sub_hdr(ws, row, item['subsec'], nc=6)
                cur_sub = item['subsec']; alt = False
            bg2 = C_ALT_BG if alt else None
            ws.row_dimensions[row].height = max(14,min(-(-len(item['desc'])//62)*14,80))
            for j,(v,a) in enumerate(zip(
                [item['pt'], item['desc'], item['size'],
                 item['qty_raw'], item['unit'], label],
                ['center','left','center','center','center','center']), 1):
                c = ws.cell(row=row, column=j, value=v)
                st(c, sz=9, bg=bg2, h=a, wrap=True)
            row += 1; alt = not alt

    write_group(fab,  'FABRICATION MATERIALS', C_FAB_BG)
    write_group(erec, 'ERECTION MATERIALS',    C_EREC_BG)
    ws.freeze_panes = 'A4'

# ================================================================
# MAIN
# ================================================================
# ============================================================
# FIX 2025: Self-validation + Hybrid source detection
# ============================================================
_PY_FOOTER_MARKERS = ("Auto-generated by mto_from_dwg.py",
                      "Auto-generated by mto_from_dxf.py",
                      "Auto-generated by mto_merge.py")

def _detect_source(filepath):
    """Detect: file LISP (no Py footer) hay file Python."""
    if not filepath.lower().endswith('.xlsx'):
        return 'CSV/legacy'
    try:
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        for r in range(max(1, ws.max_row - 30), ws.max_row + 1):
            for c in range(1, min(ws.max_column, 4) + 1):
                v = ws.cell(r, c).value
                if v and any(m in str(v) for m in _PY_FOOTER_MARKERS):
                    wb.close()
                    return 'Python'
        wb.close()
        return 'LISP (authoritative)'
    except Exception:
        return 'unknown'

def _qty_to_float(s):
    raw = str(s or '').replace(',', '').strip()
    m = re.search(r'\d+\.?\d*|\.\d+', raw)
    if not m: return 0.0
    try: return float(m.group())
    except: return 0.0

def _validate_item(item):
    warns = []
    desc = (item.get('desc') or '').strip()
    size = (item.get('size') or '').strip()
    # mto_merge dung qty_raw, mto_from_dwg/dxf dung qty
    qty_raw = item.get('qty_raw', item.get('qty', ''))
    subsec = (item.get('subsec') or '').upper()
    du = desc.upper()
    q = _qty_to_float(qty_raw)
    if q <= 0:
        warns.append(f'qty<=0 ({qty_raw!r})')
    needs_size = not any(k in du for k in ['BOLT', 'GASKET', 'GKT', 'STRAINER',
                                            'INSTRUMENT', 'NUT', 'WASHER'])
    if needs_size and not size:
        if not (subsec == 'SUPPORTS' and (
                'STRUCTURE' in du or 'BRACKET' in du or 'PAD' in du)):
            warns.append('size missing')
    if not re.search(r'\b(ASTM|ASME|MSS|ANSI|API|EN\s*\d|ISO\s*\d|DIN|A105|A106|A234|A193|A194)\b', du):
        if not (subsec == 'SUPPORTS' and len(desc) < 60):
            warns.append('no spec marker')
    try:
        expected = get_subsec(desc)
        if expected and expected != subsec:
            warns.append(f'subsec mismatch (file={subsec}, classifier={expected})')
    except Exception:
        pass
    if du.count('ASTM A') > 1 and 'GALVANIZED AS PER' not in du:
        warns.append('multiple ASTM specs (concat bug?)')
    if du.count('ASME B16') > 2:
        warns.append('multiple ASME B16 specs (concat bug?)')
    return warns

def _write_audit_sheets(out_path, hybrid_stats, warnings):
    if not os.path.exists(out_path):
        return
    try:
        wb = openpyxl.load_workbook(out_path)
    except Exception:
        return
    for name in ['AUDIT_HYBRID', 'AUDIT_WARN']:
        if name in wb.sheetnames:
            wb.remove(wb[name])
    ws = wb.create_sheet('AUDIT_HYBRID')
    ws.append(['FILE', 'SOURCE', 'NUM_ITEMS', 'NOTE'])
    from openpyxl.styles import Font
    for c in range(1, 5): ws.cell(1, c).font = Font(bold=True)
    for d in hybrid_stats:
        ws.append([d['file'], d['source'], d['num_items'], d.get('note', '')])
    for col, w in zip('ABCD', [40, 22, 12, 50]): ws.column_dimensions[col].width = w
    ws = wb.create_sheet('AUDIT_WARN')
    ws.append(['FILE', 'DESC', 'SIZE', 'QTY', 'SUBSEC', 'WARNINGS'])
    for c in range(1, 7): ws.cell(1, c).font = Font(bold=True)
    for w in warnings:
        ws.append([w['file'], w['desc'][:120], w['size'], w['qty'],
                   w['subsec'], '; '.join(w['warns'])])
    for col, w_ in zip('ABCDEF', [30, 80, 12, 8, 22, 60]): ws.column_dimensions[col].width = w_
    try:
        wb.save(out_path)
    except PermissionError:
        wb.save(out_path.replace('.xlsx', f'_{int(time.time())}.xlsx'))


def main(files, no_validate=False):
    print(f"\nDoc {len(files)} file...")
    if no_validate is False and os.environ.get('MTO_NO_VALIDATE', '').lower() in ('1','true','yes'):
        no_validate = True
    all_items = []
    hybrid_stats = []
    for f in files:
        items = read_file(f)
        all_items.extend(items)
        src = _detect_source(f)
        print(f"  [{src}] {os.path.basename(f)}: {len(items)} muc")
        hybrid_stats.append({'file': os.path.basename(f), 'source': src,
                             'num_items': len(items), 'note': ''})

    # Track item -> file mapping cho audit
    file_per_item = []
    idx = 0
    for f, st in zip(files, hybrid_stats):
        for _ in range(st['num_items']):
            if idx < len(all_items):
                file_per_item.append(os.path.basename(f))
                idx += 1

    print(f"\nTong: {len(all_items)} muc")
    merged = merge_items(all_items)
    # Dem cac dong duoc gop
    dup = sum(1 for m in merged if len(m['lines']) > 1)
    print(f"Sau gop: {len(merged)} loai ({dup} loai duoc cong don)")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    write_summary(wb, merged, files)
    print("Da tao sheet SUMMARY")

    lines = list(OrderedDict.fromkeys(i['line'] for i in all_items))
    for line in lines:
        line_items = [i for i in all_items if i['line'] == line]
        write_detail(wb, line_items, line)
        print(f"Da tao sheet: {line}")

    # Luu cung thu muc voi file dau tien
    out_dir = os.path.dirname(os.path.abspath(files[0]))
    out_path = os.path.join(out_dir, 'MTO_TONG_HOP.xlsx')
    wb.save(out_path)

    # Audit: validate moi item -> AUDIT_HYBRID + AUDIT_WARN
    if not no_validate:
        warnings_list = []
        for it, fname in zip(all_items, file_per_item):
            ws_ = _validate_item(it)
            if ws_:
                warnings_list.append({'file': fname, 'desc': it.get('desc', ''),
                                      'size': it.get('size', ''),
                                      'qty': it.get('qty_raw', it.get('qty', '')),
                                      'subsec': it.get('subsec', ''), 'warns': ws_})
        _write_audit_sheets(out_path, hybrid_stats, warnings_list)
        print(f"  AUDIT: {len(warnings_list)} warning")

    print(f"\n{'='*55}")
    print(f"XONG! Da luu tai: {out_path}")
    print(f"  Sheet SUMMARY : {len(merged)} loai vat lieu ({dup} cong don)")
    print(f"  Sheet chi tiet: {len(lines)} ban ve")
    print(f"{'='*55}")
    return out_path

if __name__ == "__main__":
    if len(sys.argv) > 1:
        files = sys.argv[1:]
    else:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk(); root.withdraw()
        files = list(filedialog.askopenfilenames(
            title='Chon cac file MTO can gop (giu Ctrl de chon nhieu)',
            filetypes=[('Excel/CSV','*.xlsx *.xls *.csv'),
                       ('Excel','*.xlsx'),('CSV','*.csv'),('All','*.*')]
        ))
        if not files:
            print("Khong chon file. Thoat.")
            sys.exit(0)

    out = main(files)
    if out:
        import subprocess
        subprocess.Popen(['start', '', out], shell=True)
