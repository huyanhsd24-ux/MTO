#!/usr/bin/env python3
"""
mto_from_dwg.py v1.1 (2026-04-22) - Xuat MTO tu file DWG khong can mo AutoCAD thu cong
Buoc 1: Chuyen DWG -> DXF (dung ODA File Converter hoac AutoCAD)
Buoc 2: Doc DXF va xuat MTO ra Excel

Yeu cau:
  - Python 3 + openpyxl
  - ODA File Converter (mien phi): https://www.opendesign.com/guestfiles/oda_file_converter
    Hoac AutoCAD da cai dat

Su dung:
  python mto_from_dwg.py file1.dwg file2.dwg ...
  Hoac double-click de chon file
"""
# Changelog v4.3 / v1.1 (2026-04-22):
#   - Them extract_bom_table(): ho tro ban ve ISO dang BILL OF MATERIALS (AutoCAD TABLE)
#   - Them _parse_dxf_no_hfilter(): bypass hline-filter cho layer Table
#     (tranh mat rows bi duong ke ngang xoa - FULL COUPLING, REDUCING COUPLING v.v.)
#   - Fix find_mto_layer(): bo fallback sai sang layer nhieu text nhat
#   - Fix find_lineno(): mo rong y<150, loai tru filepath C:\...
#   - Fix detect_cols() fail -> thu BOM fallback thay vi return []
#   - Fix subsec_from_desc(): nhan dang "GKT" la viet tat cua GASKET

import sys, os, re, subprocess, shutil, tempfile, time, pickle, hashlib
from collections import OrderedDict, Counter
from functools import lru_cache

# FIX 2025: Item-level cache version. Bump khi schema item thay doi.
_ITEM_CACHE_VERSION = 'v3-2025'
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# --- STYLE CACHE ---
_S   = Side(style="thin", color="00BFBFBF")
_BDR = Border(left=_S, right=_S, top=_S, bottom=_S)

@lru_cache(maxsize=128)
def _font(bold, sz, fc): return Font(name="Arial", bold=bold, size=sz, color=fc or "00000000")
@lru_cache(maxsize=32)
def _fill(bg): return PatternFill("solid", start_color=bg)
@lru_cache(maxsize=32)
def _align(h, wrap, indent): return Alignment(horizontal=h, vertical="center", wrap_text=wrap, indent=indent)


ODA_PATHS = [
    r"C:\Program Files\ODA\ODAFileConverter\ODAFileConverter.exe",
    r"C:\Program Files (x86)\ODA\ODAFileConverter\ODAFileConverter.exe",
    r"C:\ODA\ODAFileConverter\ODAFileConverter.exe",
    "ODAFileConverter",
]

# FIX 2025: libredwg's dwg2dxf - cli batch converter, ~10x nhanh hon ODA
LIBREDWG_PATHS = [
    "dwg2dxf",  # Da co tren PATH
    r"C:\Program Files\libredwg\bin\dwg2dxf.exe",
    r"C:\libredwg\bin\dwg2dxf.exe",
    r"C:\msys64\mingw64\bin\dwg2dxf.exe",
    r"C:\Program Files (x86)\libredwg\bin\dwg2dxf.exe",
    "/usr/bin/dwg2dxf",
    "/usr/local/bin/dwg2dxf",
]

ACAD_PATHS = [
    r"C:\Program Files\Autodesk\AutoCAD 2025\acad.exe",
    r"C:\Program Files\Autodesk\AutoCAD 2024\acad.exe",
    r"C:\Program Files\Autodesk\AutoCAD 2023\acad.exe",
    r"C:\Program Files\Autodesk\AutoCAD 2022\acad.exe",
    r"C:\Program Files\Autodesk\AutoCAD 2021\acad.exe",
    r"C:\Program Files\Autodesk\AutoCAD 2020\acad.exe",
    r"C:\Program Files\Autodesk\AutoCAD 2019\acad.exe",
]

C_TITLE="001F4E79"
C_HDR_BG="001F4E79"; C_HDR_FG="00FFFFFF"; C_LINE_BG="00D9E1F2"
C_FAB_BG="002E75B6"; C_EREC_BG="0070AD47"; C_SUB_BG="005B9BD5"; C_NEW_MAT_BG="00C55A11"
C_ALT_BG="00EBF3FB"; C_FOOT_FG="00808080"

SUBSEC_ORDER = ["PIPE","FITTINGS","FLANGES","GASKETS","BOLTS",
                "VALVES / IN-LINE ITEMS","SPECIALTY ITEMS","INSTRUMENTS","SUPPORTS","OTHERS"]
_SUBSEC_IDX = {s: i for i, s in enumerate(SUBSEC_ORDER)}  # O(1) sort-key lookup

# Cac tieu muc mac dinh thuoc ERECTION MATERIALS (con lai la FABRICATION)
# Ap dung nhat quan cho moi ban ve, duoc dung khi phan loai NEW MATERIALS
EREC_SUBSECS = {"GASKETS","BOLTS","VALVES / IN-LINE ITEMS","SPECIALTY ITEMS","INSTRUMENTS","SUPPORTS"}

# Gia do SUPPORTS duoc han vao ong tai xuong (FABRICATION), khong phai lap dat ngoai cong truong
# Neu mo ta chua cac tu khoa nay -> xep vao FABRICATION du subsec = SUPPORTS
FAB_SUPPORT_KEYWORDS = [
    "SHOE","DUMMY","TRUNNION",
    "WEAR PAD","WEAR PLATE",
    "LIFTING LUG","LUG",
]

def _is_erec_item(i):
    """Tra ve True neu item thuoc ERECTION MATERIALS.
    Vat tu SUPPORTS co tu khoa han-tai-xuong (shoe, dummy...) -> FABRICATION."""
    if i["subsec"] not in EREC_SUBSECS:
        return False
    if i["subsec"] == "SUPPORTS":
        d = i.get("desc","").upper()
        if any(k in d for k in FAB_SUPPORT_KEYWORDS):
            return False
    return True

def _norm_subsec(s):
    """Chuan hoa ten tieu muc: viet hoa, cat trang thua, chuan hoa dau /"""
    return re.sub(r'\s*/\s*','/',re.sub(r'\s+',' ',s.upper()).strip())

# Anh xa tu ten chuan hoa -> ten chinh thuc trong SUBSEC_ORDER
_SUBSEC_CANON = {_norm_subsec(s): s for s in SUBSEC_ORDER}

_BRACKET_PAT = re.compile(r'^<\d+>$')
_QTY_UNIT_RE = re.compile(r'^([0-9]*\.?[0-9]+)\s*(M|EA|SET|PCS|LM|KG|TON|NOS|LF)$', re.IGNORECASE)
_SHT_RE      = re.compile(r'^(.+?)[\s_]+(?:Sht|Sheet|SHT)[\s_]*(\d+)$', re.IGNORECASE)
_RE_SHT_SUF  = re.compile(r'[\s_-]+(?:SHT|Sht|Sheet)[\s_-]*\d+$', re.IGNORECASE)
_RE_SIZE_PFX = re.compile(r'^(\d+(?:[-/]\d+)?)(\s*[-_])')

def _dwg_name_to_lineno(name):
    """Chuyen filename DWG thanh line number sach de attribution chinh xac.
    Vi du:
      '6-FW-110403-S1RW-NI-SHT-01' -> '6"-FW-110403-S1RW-NI'
      '3-FW-110415_S1RW-NI-SHT-02' -> '3"-FW-110415_S1RW-NI'
      '6-FW-110406_S1RW-NI-SHT 01' -> '6"-FW-110406_S1RW-NI'
    Luon dung filename -> tranh bug find_lineno nhat nham cross-reference
    hoac filepath trong title block."""
    if not name:
        return 'UNKNOWN'
    # Bo duong dan neu co, bo extension
    s = os.path.splitext(os.path.basename(name))[0]
    # Bo suffix -SHT-01 / _Sht_02 / ...
    s = _RE_SHT_SUF.sub('', s)
    # Chen " sau so dau (size prefix) neu co pattern <size>-<FW|PF|...>
    m = _RE_SIZE_PFX.match(s)
    if m:
        s = f'{m.group(1)}"{m.group(2)}{s[m.end():]}'
    return s

# --- PRE-COMPILED REGEX (parse hot loop) ---
_RE_MFMT  = re.compile(r'\\[A-Za-z][^;]*;')
_RE_MBRC  = re.compile(r'[{}]')
_RE_MK    = re.compile(r'\\K', re.IGNORECASE)
_RE_MK_SP = re.compile(r'\\K.*?\\k', re.IGNORECASE | re.DOTALL)
_RE_MK_TL = re.compile(r'\\K.*',    re.IGNORECASE)
_RE_ALPHA = re.compile(r'[A-Za-z]')
_RE_DIGIT = re.compile(r'[0-9]')
_RE_LINENO= re.compile(r'[0-9].{1,5}[-][A-Za-z].{1,10}[-]')

# --- PRE-COMPILED REGEX (subsec_from_desc) ---
_RE_BY_INST   = re.compile(r'BY\s*/\s*INST')
# Instrument/actuated valve tag abbreviations (SDV, MOV, AOV, ...)
_RE_VALVE_TAG = re.compile(
    r'\b(SDV|EBV|MOV|AOV|SOV|ESV|ROV|HOV|POV|'
    r'PSV|PRV|TSV|SRV|RV|'
    r'PCV|LCV|FCV|TCV|HCV|'
    r'ZV|BDV|ESDV|HIPPS)\b'
)
_RE_TEE       = re.compile(r'\bTEE\b')
_RE_CAP_START = re.compile(r'^CAP[\s,;]')
_RE_CROSS     = re.compile(r'\bCROSS\b(?!\s*SECTION)')
_RE_FLANGE_ST = re.compile(r'^FLANGE[\s,;]|^BLIND FLANGE|^SPEC(?:TACLE)? BLIND|^SPACER[\s,]'
                            r'|^WELD(?:ING)? NECK|^SLIP.ON|^SOCKET WELD|^THREADED FLANGE'
                            r'|^LAP JOINT FLANGE|^RAISED FACE')
_RE_ANCH_BOLT = re.compile(r'\bANCHOR\s+BOLT')
_RE_U_BOLT    = re.compile(r'\bU-?BOLT\b')
_RE_BOLT_KW   = re.compile(r'\bSTUDBOLT[S]?\b|\bBOLT[S]?\b|\bSTUD[S]?\b|\bNUT[S]?\b|\bWASHER[S]?\b')
# Desc leading with a bolt-material -> BOLTS even when "FLANGE" appears later.
# e.g. "STUD BOLT 2 NUTS, ..., WELDNECK FLANGE, ..." describes a bolt for a
# flange connection; the item IS the bolt. U-BOLT excluded (-> SUPPORTS).
_RE_BOLT_HEAD = re.compile(
    r'^(STUDBOLT[S]?|STUD\s+BOLT[S]?|STUD[S]?\b(?!\s*END)|'
    r'BOLT[S]?\b|HEX\s*BOLT[S]?|HEXAGON[AL]*\s*BOLT[S]?|MACHINE\s+BOLT[S]?|'
    r'EYE\s+BOLT[S]?|HOOK\s+BOLT[S]?|ANCHOR\s+BOLT[S]?|'
    r'NUT[S]?\b|HEX\s*NUT[S]?|LOCK\s*NUT[S]?|'
    r'WASHER[S]?\b|LOCK\s+WASHER[S]?|'
    r'SCREW[S]?\b|CAP\s+SCREW[S]?|SET\s+SCREW[S]?|'
    r'THREADED\s+ROD[S]?|FASTENER[S]?)(?![A-Z])'
)
_RE_SUP_START = re.compile(r'^(SHOE|SUPPORT|DUMMY|TRUNNION|LUG|ANCHOR|SNUBBER|STRUT|SADDLE|CLAMP)[\s,;]')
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
# Structural / clamp words reachable anywhere in description (catch typos / forms)
_RE_SUP_WB    = re.compile(r'\bSUPPORT\b|\bHANGER\b|\bBRACKET[S]?\b|'
                           r'\bREINFORCING\s+PAD\b|\bREINFORCEMENT\s+PAD\b|'
                           r'\bRE[-\s]?PAD\b|\bWEAR\s+(PAD|PLATE)\b|'
                           r'\b[LUTCIHZ][-\s]+SHAPE\b|\bT[-\s]+POST\b|'
                           r'\bSTRUCTURAL\s+SUPPORT\b|\bSTEEL\s+STRUCTURE\b|'
                           r'\bBASE\s+PLATE\b|\bGUSSET\s+PLATE\b|\bSTIFFENER\b')
_RE_GUIDE_WB  = re.compile(r'\bGUIDE\b|\bHOLD[\s\-]DOWN\b')
_RE_TUBE_ST   = re.compile(r'^TUBE[\s,;]')

def _fmt_linenos(lines):
    """Nhom line numbers lai de gon hon:
    - Neu co _Sht_ / Sheet suffix -> nhom theo prefix: 'L (Sht 2, 3, 4)'
    - Neu nhieu line numbers co common prefix (ket thuc tai '-') -> nhom:
        '4-PF-F1034 (3A01-N, 3B01-N)'
    - Con lai -> xep doc, moi dong 1 line number."""
    if not lines: return '', 1
    if len(lines) == 1: return lines[0], 1
    # --- Thu gom kieu Sht ---
    sht_groups={}; sht_order=[]; ungrouped=[]
    for ln in lines:
        m=_SHT_RE.match(ln)
        if m:
            pfx=m.group(1)
            if pfx not in sht_groups: sht_groups[pfx]=[]; sht_order.append(pfx)
            sht_groups[pfx].append(m.group(2))
        else:
            ungrouped.append(ln)
    parts=[]
    for key in sht_order:
        shts=sht_groups[key]
        if len(shts)==1: parts.append(f"{key}_Sht_{shts[0]}")
        else: parts.append(f"{key} (Sht {', '.join(shts)})")
    # --- Thu gom ungrouped theo common prefix ket thuc tai '-' ---
    if len(ungrouped)>=2:
        common=os.path.commonprefix(ungrouped)
        cut=common.rfind('-')
        if cut>3:
            pfx2=common[:cut]
            sfxs=[ln[cut+1:] for ln in ungrouped]
            parts.append(pfx2+'\n'+'|'.join(sfxs))
        else:
            parts.extend(ungrouped)
    elif ungrouped:
        parts.extend(ungrouped)
    joined='\n'.join(parts)
    return joined, joined.count('\n')+1

def _vis_lines(txt, col_w=28):
    """Dem tong so dong hien thi thuc te (ke ca wrap khi dong qua dai).
    col_w: do rong hien thi tinh bang ky tu (~ col pixel / 7)."""
    total=0
    for seg in txt.split('\n'):
        total+=max(1,-(-len(seg)//col_w))
    return total

def find_oda():
    for p in ODA_PATHS:
        if os.path.exists(p):
            return p
        found = shutil.which(p)
        if found:
            return found
    return None

def find_libredwg():
    """Tim binary dwg2dxf cua libredwg."""
    for p in LIBREDWG_PATHS:
        if os.path.exists(p):
            return p
        found = shutil.which(p)
        if found:
            return found
    return None

def convert_with_libredwg(dwg_files, out_dir, max_parallel=None):
    """FIX 2025: dung libredwg's dwg2dxf - CLI nhanh nhat, khong can Autodesk.
    Tai mien phi: https://github.com/LibreDWG/libredwg/releases (Windows binary)"""
    dwg2dxf = find_libredwg()
    if not dwg2dxf:
        return None, "libredwg dwg2dxf khong tim thay"

    if max_parallel is None:
        try:
            max_parallel = int(os.environ.get('MTO_LIBREDWG_PARALLEL', '0'))
        except ValueError:
            max_parallel = 0
    if max_parallel <= 0:
        try:
            import multiprocessing
            max_parallel = multiprocessing.cpu_count()
        except Exception:
            max_parallel = 4
    max_parallel = max(1, min(max_parallel, len(dwg_files)))
    print(f"  Dung libredwg dwg2dxf: {dwg2dxf}  (parallel={max_parallel})")

    def _one(dwg_path):
        name = os.path.splitext(os.path.basename(dwg_path))[0]
        out_dxf = os.path.join(out_dir, name + '.dxf')
        # dwg2dxf output ra current dir hoac --file. Ta cd vao out_dir.
        try:
            r = subprocess.run([dwg2dxf, '-y', '--as', 'r2010', dwg_path],
                               capture_output=True, text=True, timeout=120,
                               cwd=out_dir)
            if os.path.exists(out_dxf) and os.path.getsize(out_dxf) > 100:
                return out_dxf
        except Exception:
            pass
        return None

    dxf_files = []
    t0 = time.time()
    from concurrent.futures import ThreadPoolExecutor, as_completed
    with ThreadPoolExecutor(max_workers=max_parallel) as ex:
        futs = {ex.submit(_one, dwg): dwg for dwg in dwg_files}
        done = 0
        for fut in as_completed(futs):
            dwg = futs[fut]
            r = fut.result()
            done += 1
            elapsed = time.time() - t0
            avg = elapsed / done
            eta = avg * (len(dwg_files) - done) / max_parallel
            status = "OK" if r else "FAIL"
            if done % 5 == 0 or done == len(dwg_files) or not r:
                print(f"    [{done}/{len(dwg_files)}] {status} {os.path.basename(dwg)} (ETA {eta:.0f}s)")
            if r: dxf_files.append(r)
    return (dxf_files if dxf_files else None), None

def find_acad():
    for p in ACAD_PATHS:
        if os.path.exists(p):
            return p
    return None

def convert_with_oda(dwg_files, out_dir):
    oda = find_oda()
    if not oda:
        return None, "ODA File Converter khong tim thay"

    print(f"  Dung ODA: {oda}")

    tmp_in = tempfile.mkdtemp(prefix='mto_dwg_in_')
    try:
        for f in dwg_files:
            shutil.copy2(f, tmp_in)

        cmd = [oda, tmp_in, out_dir, "ACAD2010", "DXF", "0", "1"]
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=300)

        if result.returncode != 0:
            return None, f"ODA loi: {result.stderr}"

        dxf_files = []
        for f in dwg_files:
            dxf_name = os.path.splitext(os.path.basename(f))[0] + ".dxf"
            dxf_path = os.path.join(out_dir, dxf_name)
            if os.path.exists(dxf_path):
                dxf_files.append(dxf_path)

        return dxf_files, None
    except subprocess.TimeoutExpired:
        return None, "ODA timeout (qua 2 phut)"
    except Exception as e:
        return None, str(e)
    finally:
        shutil.rmtree(tmp_in, ignore_errors=True)

def convert_with_acad_com(dwg_files, out_dir, no_audit=False):
    """FIX 2025: dung 1 instance AutoCAD qua COM (pywin32) cho TAT CA file.
    Tiet kiem ~30s startup x N file. Chi can `pip install pywin32`.
    Tang toc ~10x cho user dung AutoCAD."""
    try:
        import win32com.client
        import pythoncom
    except ImportError:
        return None, "pywin32 chua cai (pip install pywin32) - bo qua COM"

    pythoncom.CoInitialize()
    try:
        try:
            acad = win32com.client.Dispatch("AutoCAD.Application")
        except Exception as e:
            return None, f"Khong khoi dong AutoCAD COM: {e}"

        try:
            acad.Visible = False  # an cua so cho nhanh hon
        except Exception:
            pass

        print(f"  Dung AutoCAD COM (1 instance cho {len(dwg_files)} file)")
        dxf_files = []
        t0 = time.time()
        for i, dwg_path in enumerate(dwg_files, 1):
            dwg_path = os.path.abspath(dwg_path)
            name = os.path.splitext(os.path.basename(dwg_path))[0]
            out_dxf = os.path.join(out_dir, name + '.dxf')
            try:
                doc = acad.Documents.Open(dwg_path, True)  # True = read-only
                if not no_audit:
                    try: doc.Audit(False)  # False = ko sua, chi check
                    except Exception: pass
                # Switch to Model Space
                try: doc.ActiveSpace = 0
                except Exception: pass
                # DXFOUT 16 places (default precision)
                doc.SaveAs(out_dxf, 67)  # 67 = ac2018_dxf; thu cac value khac neu loi
                doc.Close(False)
                if os.path.exists(out_dxf) and os.path.getsize(out_dxf) > 100:
                    dxf_files.append(out_dxf)
                    status = "OK"
                else:
                    # Retry with diff format const
                    status = "FAIL"
            except Exception as e:
                # Vai phien ban AutoCAD khong support format const 67
                # Fallback: dung SendCommand de chay DXFOUT lenh
                try:
                    doc = acad.ActiveDocument
                    cmd = '_-DXFOUT\n"{}"\n16\n'.format(out_dxf.replace("\\","/"))
                    doc.SendCommand(cmd)
                    doc.Close(False)
                    if os.path.exists(out_dxf) and os.path.getsize(out_dxf) > 100:
                        dxf_files.append(out_dxf); status = "OK"
                    else: status = "FAIL"
                except Exception:
                    status = f"FAIL ({type(e).__name__})"

            elapsed = time.time() - t0
            avg = elapsed / i
            eta = avg * (len(dwg_files) - i)
            print(f"    [{i}/{len(dwg_files)}] {status} {os.path.basename(dwg_path)} (avg {avg:.1f}s/file, ETA {eta:.0f}s)")

        try: acad.Quit()
        except Exception: pass
        return (dxf_files if dxf_files else None), None
    finally:
        try: pythoncom.CoUninitialize()
        except Exception: pass

def _convert_one_acad(acad, dwg_path, out_dir, no_audit=False):
    """Chuyen 1 file DWG bang AutoCAD. Tra ve duong dan DXF hoac None."""
    dwg_name = os.path.basename(dwg_path)
    dxf_name = os.path.splitext(dwg_name)[0] + ".dxf"
    dxf_path = os.path.join(out_dir, dxf_name)
    tmp_dir = tempfile.mkdtemp(prefix='acad_')
    safe_dwg = os.path.join(tmp_dir, "in.dwg")
    safe_dxf = os.path.join(tmp_dir, "out.dxf")
    dwg_path = dwg_path.strip().strip('"').strip("'")
    if not os.path.exists(dwg_path):
        shutil.rmtree(tmp_dir, ignore_errors=True)
        return None
    try:
        shutil.copy2(dwg_path, safe_dwg)
        dxf_fwd = safe_dxf.replace("\\", "/")
        safe_dxf2 = os.path.join(tmp_dir, "out2.dxf")
        dxf_fwd2 = safe_dxf2.replace("\\", "/")

        # FIX 2025: no_audit=True bo qua AUDIT step (~5-10s/file) cho file healthy
        AUD = '' if no_audit else 'AUDIT\nY\n'
        AUD_ = '' if no_audit else '_AUDIT\nY\n'
        scr_path = os.path.join(tmp_dir, "go.scr")
        with open(scr_path, 'w') as s:
            s.write(AUD + 'MODEL\nDXFOUT\n'); s.write('"' + dxf_fwd2 + '"\n16\nQUIT\nY\n')
        scr2 = os.path.join(tmp_dir, "go2.scr")
        with open(scr2, 'w') as s:
            s.write(AUD + 'MODEL\nDXFOUT\n'); s.write('"' + dxf_fwd + '"\n16\nQUIT\nY\n')
        scr3 = os.path.join(tmp_dir, "go3.scr")
        with open(scr3, 'w') as s:
            s.write(AUD_ + 'MODEL\n_DXFOUT\n'); s.write('"' + dxf_fwd + '"\n16\n_QUIT\nY\n')

        def _try(cmd_extra, out_dxf):
            try:
                cmd = [acad, "/nologo", "/nossm"] + cmd_extra
                subprocess.run(cmd, capture_output=True, text=True, timeout=180)
                return os.path.exists(out_dxf) and os.path.getsize(out_dxf) > 100
            except Exception:
                return False

        ok = False
        if _try(["/b", scr_path, safe_dwg], safe_dxf2):
            shutil.copy2(safe_dxf2, dxf_path); ok = True
        elif _try(["/b", scr2, safe_dwg], safe_dxf):
            shutil.copy2(safe_dxf, dxf_path); ok = True
        elif _try([safe_dwg, "/b", scr3], safe_dxf):
            shutil.copy2(safe_dxf, dxf_path); ok = True
        return dxf_path if ok else None
    except Exception:
        return None
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

def convert_with_acad(dwg_files, out_dir, max_parallel=None, no_audit=False):
    """FIX 2025: parallelize AutoCAD -> 4x nhanh voi 4 workers.
    max_parallel: so AutoCAD chay dong thoi (default 4, nho hon neu may yeu).
    Co the override bang bien moi truong MTO_ACAD_PARALLEL=N.
    no_audit: bo qua AUDIT step (cho file healthy) -> 30% nhanh hon."""
    acad = find_acad()
    if not acad:
        return None, "AutoCAD khong tim thay"
    if max_parallel is None:
        try:
            max_parallel = int(os.environ.get('MTO_ACAD_PARALLEL', '4'))
        except ValueError:
            max_parallel = 4
    if no_audit is False and os.environ.get('MTO_NO_AUDIT', '').lower() in ('1','true','yes'):
        no_audit = True
    max_parallel = max(1, min(max_parallel, len(dwg_files)))
    print(f"  Dung AutoCAD: {acad}  (parallel={max_parallel}, audit={'OFF' if no_audit else 'ON'})")

    dxf_files = []
    t0 = time.time()
    if max_parallel == 1:
        # Serial
        for i, dwg in enumerate(dwg_files, 1):
            r = _convert_one_acad(acad, dwg, out_dir, no_audit=no_audit)
            elapsed = time.time() - t0
            avg = elapsed / i
            eta = avg * (len(dwg_files) - i)
            status = "OK" if r else "FAIL"
            print(f"    [{i}/{len(dwg_files)}] {status} {os.path.basename(dwg)} (avg {avg:.1f}s/file, ETA {eta:.0f}s)")
            if r: dxf_files.append(r)
    else:
        # Parallel via threads (I/O-bound subprocess calls)
        from concurrent.futures import ThreadPoolExecutor, as_completed
        with ThreadPoolExecutor(max_workers=max_parallel) as ex:
            futs = {ex.submit(_convert_one_acad, acad, dwg, out_dir, no_audit): dwg for dwg in dwg_files}
            done = 0
            for fut in as_completed(futs):
                dwg = futs[fut]
                r = fut.result()
                done += 1
                elapsed = time.time() - t0
                avg = elapsed / done
                eta = avg * (len(dwg_files) - done) / max_parallel
                status = "OK" if r else "FAIL"
                print(f"    [{done}/{len(dwg_files)}] {status} {os.path.basename(dwg)} (ETA {eta:.0f}s)")
                if r: dxf_files.append(r)

    # Kiem tra chat luong
    bad = 0
    for p in dxf_files:
        try:
            raw = open(p, 'r', encoding='cp1252', errors='replace').read()
            txt = raw.count('\nTEXT\r') + raw.count('\nTEXT\n') + raw.count('\nMTEXT\r') + raw.count('\nMTEXT\n')
            if txt < 50:
                bad += 1
        except Exception:
            pass
    if bad:
        print(f"  CANH BAO: {bad}/{len(dxf_files)} file DXF co < 50 TEXT entity - thu RECOVER roi luu lai")

    return (dxf_files if dxf_files else None), None

def _dxf_cache_dir_for(dwg_files):
    """Folder chua DXF cache: co_the dung lai giua cac lan chay."""
    # Dung thu muc DXF ben canh DWG thu nhat: de user khong mat cache khi reboot
    if not dwg_files:
        return tempfile.mkdtemp(prefix='mto_dxf_')
    base = os.path.dirname(os.path.abspath(dwg_files[0]))
    cache = os.path.join(base, '_mto_dxf_cache')
    try:
        os.makedirs(cache, exist_ok=True)
        return cache
    except Exception:
        return tempfile.mkdtemp(prefix='mto_dxf_')

def _split_cached_dwgs(dwg_files, cache_dir):
    """Phan loai dwg_files thanh (da_co_dxf, can_chuyen) de skip conversion."""
    cached_dxfs = []
    need_convert = []
    for f in dwg_files:
        name = os.path.splitext(os.path.basename(f))[0]
        dxf_path = os.path.join(cache_dir, name + '.dxf')
        if os.path.exists(dxf_path):
            try:
                # DXF moi hon DWG -> tai su dung
                if os.path.getmtime(dxf_path) >= os.path.getmtime(f) and os.path.getsize(dxf_path) > 100:
                    cached_dxfs.append(dxf_path)
                    continue
            except Exception:
                pass
        need_convert.append(f)
    return cached_dxfs, need_convert

def dwg_to_dxf(dwg_files, no_audit=False):
    """FIX 2025: thu cac converter theo thu tu (nhanh nhat truoc):
       1. libredwg dwg2dxf (binary CLI - ~10x ODA)
       2. ODA File Converter (batch)
       3. AutoCAD COM via pywin32 (1 instance - 10x acad serial)
       4. AutoCAD parallel exec (4 workers)"""
    t0 = time.time()
    out_dir = _dxf_cache_dir_for(dwg_files)
    print(f"\n  Thu muc DXF cache: {out_dir}")

    # DXF caching - skip conversion if DXF moi hon DWG
    cached, need_conv = _split_cached_dwgs(dwg_files, out_dir)
    if cached:
        print(f"  Cache hit: {len(cached)}/{len(dwg_files)} file (bo qua conversion)")

    if not need_conv:
        print(f"  Tat ca {len(dwg_files)} file da co DXF cache - skip conversion")
        return cached, out_dir

    print(f"\n  Can chuyen {len(need_conv)} file DWG -> DXF")

    # 1. libredwg (fastest - free open source, no Autodesk needed)
    print("  [1/4] Tim libredwg dwg2dxf...")
    conv_dxfs, err = convert_with_libredwg(need_conv, out_dir)
    if conv_dxfs:
        elapsed = time.time() - t0
        print(f"  libredwg: Chuyen thanh cong {len(conv_dxfs)}/{len(need_conv)} file ({elapsed:.1f}s)")
        return cached + conv_dxfs, out_dir
    print(f"  libredwg: {err}")

    # 2. ODA File Converter (batch, free)
    print("  [2/4] Tim ODA File Converter...")
    conv_dxfs, err = convert_with_oda(need_conv, out_dir)
    if conv_dxfs:
        elapsed = time.time() - t0
        print(f"  ODA: Chuyen thanh cong {len(conv_dxfs)}/{len(need_conv)} file ({elapsed:.1f}s)")
        return cached + conv_dxfs, out_dir
    print(f"  ODA: {err}")

    # 3. AutoCAD COM (1 persistent instance via pywin32)
    print("  [3/4] Thu AutoCAD COM (pywin32)...")
    conv_dxfs, err = convert_with_acad_com(need_conv, out_dir, no_audit=no_audit)
    if conv_dxfs:
        elapsed = time.time() - t0
        print(f"  AutoCAD COM: Chuyen thanh cong {len(conv_dxfs)}/{len(need_conv)} file ({elapsed:.1f}s)")
        return cached + conv_dxfs, out_dir
    print(f"  AutoCAD COM: {err}")

    # 4. AutoCAD parallel exec (slowest fallback)
    print("  [4/4] Thu AutoCAD exec parallel...")
    print("  GOI Y de tang toc:")
    print("    - libredwg: tai tu https://github.com/LibreDWG/libredwg/releases (mien phi)")
    print("    - ODA: tai tu https://www.opendesign.com/guestfiles/oda_file_converter (mien phi)")
    print("    - pywin32: pip install pywin32  (cho COM mode)")
    conv_dxfs, err = convert_with_acad(need_conv, out_dir, no_audit=no_audit)
    if conv_dxfs:
        elapsed = time.time() - t0
        print(f"  AutoCAD: Chuyen thanh cong {len(conv_dxfs)}/{len(need_conv)} file ({elapsed:.1f}s)")
        return cached + conv_dxfs, out_dir

    print(f"  AutoCAD: {err}")
    if cached:
        print(f"  Van su dung {len(cached)} file tu cache")
        return cached, out_dir
    return None, out_dir

def parse_dxf(filepath):
    for enc in ["utf-8","cp1252","latin-1"]:
        try:
            with open(filepath,"r",encoding=enc,errors="replace") as f:
                raw = f.read()
            break
        except:
            raw = None
    if not raw:
        print(f"  [LOI] Khong doc duoc: {os.path.basename(filepath)}")
        return []
    lines = raw.replace('\r\n','\n').replace('\r','\n').split('\n')
    texts = []
    hlines = []  # Luu duong ngang (LINE entity) de phat hien gach ngang ve tay
    dlines = []
    i = 0
    while i < len(lines)-1:
        try:
            code  = int(lines[i].strip())
            etype = lines[i+1].strip()
            if code == 0 and etype in ("TEXT","MTEXT","ATTRIB"):
                # ATTRIB: du lieu bang dang block attribute (pho bien trong ban ve AutoCAD)
                layer=""; txt=""; x=0.0; y=0.0; tag=""
                j = i+2
                while j < len(lines)-1:
                    try:
                        c2=int(lines[j].strip()); v2=lines[j+1].strip()
                        if   c2==8:  layer=v2
                        elif c2==1:  txt=v2
                        elif c2==3:  txt=txt+v2
                        elif c2==2:  tag=v2        # ATTRIB tag (ten truong)
                        elif c2==10: x=float(v2)
                        elif c2==20: y=float(v2)
                        elif c2==0:  break
                    except: pass
                    j+=2
                txt = _RE_MFMT.sub('',txt)
                txt = _RE_MBRC.sub('',txt).strip()
                _has_strike = bool(_RE_MK.search(txt))
                if _has_strike:
                    txt_clean = _RE_MK_SP.sub('', txt)
                    txt_clean = _RE_MK_TL.sub('', txt_clean).strip()
                    if len(txt_clean) < 3:
                        i += 2
                        continue
                    txt = txt_clean
                if txt: texts.append((layer,txt,x,y))
            elif code == 0 and etype == "LINE":
                lyr=""; x1=None; y1=None; x2=None; y2=None
                j = i+2
                while j < len(lines)-1:
                    try:
                        c2=int(lines[j].strip()); v2=lines[j+1].strip()
                        if   c2==8:  lyr=v2
                        elif c2==10: x1=float(v2)
                        elif c2==20: y1=float(v2)
                        elif c2==11: x2=float(v2)
                        elif c2==21: y2=float(v2)
                        elif c2==0:  break
                    except: pass
                    j+=2
                if None not in (x1,y1,x2,y2):
                    dx = x2 - x1; dy = y2 - y1
                    if abs(dy) < 1.5 and abs(dx) > 5.0:
                        hlines.append((lyr, min(x1,x2), (y1+y2)/2.0, max(x1,x2)))
                    elif abs(dx) > 10.0 and abs(dy) > 5.0:
                        dlines.append((min(x1,x2), min(y1,y2), max(x1,x2), max(y1,y2)))
        except: pass
        i+=2
    if hlines:
        filtered = []
        for item in texts:
            layer_t, txt_t, x_t, y_t = item
            struck = any(abs(ly-y_t)<1.5 and lx1<=x_t+5<=lx2 for lyr,lx1,ly,lx2 in hlines)
            if not struck:
                filtered.append(item)
        texts = filtered
    if len(dlines) >= 2:
        used = [False] * len(dlines)
        x_zones = []
        for a in range(len(dlines)):
            if used[a]: continue
            axmin, aymin, axmax, aymax = dlines[a]
            group = [dlines[a]]
            for b in range(a+1, len(dlines)):
                if used[b]: continue
                bxmin, bymin, bxmax, bymax = dlines[b]
                overlap_x = axmin < bxmax and bxmin < axmax
                overlap_y = aymin < bymax and bymin < aymax
                if overlap_x and overlap_y:
                    group.append(dlines[b])
                    used[b] = True
            if len(group) >= 2:
                gxmin = min(d[0] for d in group)
                gymin = min(d[1] for d in group)
                gxmax = max(d[2] for d in group)
                gymax = max(d[3] for d in group)
                x_zones.append((gxmin, gymin, gxmax, gymax))
            used[a] = True
        if x_zones:
            filtered = []
            for item in texts:
                layer_t, txt_t, x_t, y_t = item
                crossed = False
                for (zx1, zy1, zx2, zy2) in x_zones:
                    if zx1 <= x_t <= zx2 and zy1 <= y_t <= zy2:
                        h = txt_t.strip().rstrip(':').strip()
                        if not _SUBSEC_CANON.get(_norm_subsec(h)):
                            crossed = True
                        break
                if not crossed:
                    filtered.append(item)
            texts = filtered
    return texts

def find_mto_layer(texts):
    """Tim layer chua bang MTO. Uu tien layer co 'FABRICATION MATERIALS'.
    Fallback: ERECTION MATERIALS, COMPONENT DESCRIPTION, DESCRIPTION.
    Neu van khong tim duoc -> tra ve None (se thu BOM fallback)."""
    best, best_len = None, 9999
    for layer,txt,x,y in texts:
        if "FABRICATION MATERIALS" in txt.upper() and len(layer)<best_len:
            best,best_len = layer,len(layer)
    if best: return best
    for layer,txt,x,y in texts:
        tu=txt.upper()
        if "ERECTION MATERIALS" in tu or "COMPONENT DESCRIPTION" in tu:
            return layer
    # KHONG fallback theo layer nhieu text nhat — tra ve None de thu BOM fallback
    return None

def detect_cols(mto_texts):
    """Phat hien vi tri cot (NO, DESC, SIZE, QTY, ITEM) tu header row.
    Ho tro nhieu ten cot khac nhau tuy theo ban ve."""
    DESC_LABELS={"COMPONENT DESCRIPTION","DESCRIPTION","MATERIAL DESCRIPTION",
                 "MATERIAL","COMPONENT DESC","MATERIAL DESC"}
    NO_LABELS={"PT","PT NO","PT. NO.","PT. NO","PT NO.","NO","NO.","ITEM NO",
               "ITEM NO.","ITEM","LINE ITEM","PT.NO."}
    SIZE_LABELS={"N.S.","N.S","SIZE","NOM SIZE","NOM. SIZE","NOM.SIZE",
                 "(INS)","(MM)","NS","NOMINAL SIZE","BORE","DN"}
    QTY_LABELS ={"QTY","QUANTITY","QTY.","TOTAL QTY","TOTAL QTY."}
    best_y=None; x_desc=None
    for txt,x,y in mto_texts:
        if txt.strip().upper() in DESC_LABELS:
            if best_y is None or y>best_y: best_y,x_desc=y,x
    # Fallback: tim dua tren "DESCRIPTION" chu khong phai exact match
    if x_desc is None:
        for txt,x,y in mto_texts:
            if "DESCRIPTION" in txt.upper() and "COMPONENT" not in txt.upper():
                if best_y is None or y>best_y: best_y,x_desc=y,x
    if x_desc is None: return None
    hrow = [(txt.strip().upper(),x) for txt,x,y in mto_texts if abs(y-best_y)<8.0]
    x_no=x_size=x_qty=x_item=None
    for txt,x in hrow:
        if txt in NO_LABELS:
            if x_no is None or x<x_no: x_no=x
        if txt in SIZE_LABELS:
            if x_size is None: x_size=x
        if txt in QTY_LABELS:
            if x_qty is None: x_qty=x
        if "ITEM CODE" in txt or txt in ("ITEM","CATALOG","CATALOG NO","CAT. NO") or "CATALOG" in txt:
            if x_item is None: x_item=x
    # Fallback data-driven: dung vi tri so co dang item number trong hang dau tien
    if x_no is None or x_size is None:
        # Tim hang PT numbers dau tien ngay duoi header
        data_rows = [(txt.strip(),x,y) for txt,x,y in mto_texts
                     if txt.strip().isdigit() and y < best_y - 1]
        if data_rows:
            data_rows.sort(key=lambda t:-t[2])
            top_y = data_rows[0][2]
            top_nos = [(x,y) for _,x,y in data_rows if abs(y-top_y)<6]
            if top_nos and x_no is None:
                x_no = min(x for x,y in top_nos)
        # Fallback x_size va x_qty dua vao x_desc
        if x_size is None: x_size = x_desc+55.0
        if x_qty  is None: x_qty  = x_desc+75.0
    if x_no   is None: x_no   = x_desc-8.5
    if x_size is None: x_size = x_desc+138.5
    if x_qty  is None: x_qty  = x_desc+157.5
    return x_no,x_desc,x_size,x_qty,x_item

def detect_sections(mto_texts, all_texts=None):
    """Tim vi tri Y cua FABRICATION MATERIALS va ERECTION MATERIALS.
    Tim tren ca mto_texts va all_texts (xu ly frozen layers)."""
    y_fab=y_erec=None
    search = list(mto_texts)
    if all_texts:
        search += [(txt,x,y) for layer,txt,x,y in all_texts]
    for item in search:
        txt,x,y = (item[0],item[1],item[2])
        tu=txt.upper()
        if "FABRICATION MATERIALS" in tu:
            if y_fab  is None or y>y_fab:  y_fab=y
        if "ERECTION MATERIALS" in tu:
            if y_erec is None or y>y_erec: y_erec=y
    if y_fab  is None: y_fab=0
    if y_erec is None: y_erec=y_fab-90
    return y_fab,y_erec

_END_RANGE_RE=re.compile(r'^(PIECE|CUT[\s_]PIPE|SPOOL[\s_]NO|WELD[\s_]LIST)\b',re.IGNORECASE)
def detect_y_range(mto_texts, y_fab):
    """Tim gioi han duoi cua bang MTO (truoc phan CUT PIPE LENGTH / PIECE).
    Chi khop 'PIECE' khi no la tu dau dong (header doc lap), tranh khop
    'PUP PIECE' trong mo ta van (vi du 'C/W 100mm PUP PIECE ASTM ...')."""
    y_end=None
    for txt,x,y in mto_texts:
        if _END_RANGE_RE.match(txt.strip()) and y<y_fab:
            if y_end is None or y>y_end: y_end=y
    y_top = y_fab+25
    y_bot = (y_end-5) if y_end is not None else (y_fab-300)
    return y_top,y_bot

def find_lineno(mto_texts, all_texts=None):
    search = all_texts if all_texts else mto_texts
    mto_ys = [y for _,_,y in mto_texts]
    y_min  = min(mto_ys) if mto_ys else 0
    EXCL   = {"ISSUED FOR","APPROVED","REVIEW","DRAWING","NOTES","DESCRIPTION",
              "DATE","BY APP","PIPING ISO","SHEET NO","DESIGN CODE","STRESS CAT",
              "TEST PRESS","OPER. PRESS","DES. PRESS","INSULATION","TRACING",
              "FACILITY","LINE NO","LINE NUMBER","P&ID","MODULE"}
    best,bs = "UNKNOWN",-9999
    for item in search:
        txt,x,y=(item[1],item[2],item[3]) if len(item)==4 else (item[0],item[1],item[2])
        # Mo rong y range: iso title block co the o y > 50
        if not ((y<150 and y>-800) or (y<y_min-5)): continue
        if len(txt)<4: continue
        if any(k in txt.upper() for k in EXCL): continue
        if txt in ("N/A","OF","Y","-","--") or "%%" in txt: continue
        if not _RE_ALPHA.search(txt) and '"' not in txt: continue
        # Loai bo duong dan file
        if (':\\' in txt or ':/' in txt): continue
        score  = txt.count('-')*10 + len(txt)
        if _RE_ALPHA.search(txt) and _RE_DIGIT.search(txt): score+=20
        if '"' in txt or "'" in txt: score+=15
        if _RE_LINENO.search(txt): score+=40
        if score>bs: best,bs=txt,score
    return best

def find_nearest(texts,tx,ty,ytol,xtol=15.0):
    best,bd=None,1e9
    for txt,x,y in texts:
        if abs(y-ty)<ytol and abs(x-tx)<xtol:
            d=(x-tx)**2+(y-ty)**2
            if d<bd: best,bd=txt,d
    return best

def has_ptno_at_y(no_list,x_no,ty,ytol=1.5):
    return any(abs(y-ty)<ytol and abs(x-x_no)<6.0 for _,x,y in no_list)

def _has_pt_between(no_list,x_no,cur_y,cand_y):
    """True neu co PT number nao nam GIUA cand_y va cur_y (exclusive).
    Ngan find_cont nhat nhung dong cont cua item khac phia duoi."""
    return any(cand_y<y<cur_y and abs(x-x_no)<6.0 for _,x,y in no_list)

def find_cont(mto_texts,x_desc,main_y,main_txt,no_list,x_no,xtol=15.0,row_gap=4.0):
    """Tim TAT CA dong tiep theo cua mo ta nhieu dong (toi da 6 dong).
    gap_max dua tren row_gap THUC TE (gap nho, da loai bo khoang cach section).
    Loai bo: column headers, <N> markers (pipe cut list), cac subsection headers."""
    SKIP={"FABRICATION MATERIALS","ERECTION MATERIALS","COMPONENT DESCRIPTION",
          "PT","NO","QTY","N.S.","PIECE","CUT","LENGTH","WEIGHT","ITEM CODE",
          "REMARKS","VALVES / IN-LINE ITEMS","SPECIALTY ITEMS","INSTRUMENTS","FLANGES","FITTINGS",
          "SUPPORTS","GASKETS","BOLTS","PIPE","OTHERS"}
    # Cap gap_min at 2.0: actual continuation-line spacing in CAD drawings is
    # ~3.5-4.0 units regardless of how many items the sheet has.  When there
    # are very few items (large row_gap) the fraction row_gap*0.25 can exceed
    # the real spacing and miss continuation lines entirely.
    gap_min=max(0.5,min(row_gap*0.25,2.0))
    gap_max=min(15.0, row_gap*2.0)   # Gioi han ketat hon: toi da 2x row_gap
    parts=[]; seen={main_txt}; cur_y=main_y
    for _ in range(6):
        best_txt,best_y,best_g=None,None,999
        for txt,x,y in mto_texts:
            gap=cur_y-y
            if gap_min<gap<gap_max and abs(x-x_desc)<xtol and txt not in seen:
                if txt.strip().upper().rstrip(': ') in SKIP: continue
                if _BRACKET_PAT.match(txt.strip()): continue  # loai <1> <3> <5>...
                if has_ptno_at_y(no_list,x_no,y): continue
                if _has_pt_between(no_list,x_no,cur_y,y): continue
                if gap<best_g: best_txt,best_y,best_g=txt,y,gap
        if best_txt is None: break
        parts.append(best_txt); seen.add(best_txt); cur_y=best_y
    return " ".join(parts) if parts else None

def calc_row_gap(no_list):
    """Tinh khoang cach dong THUC TE giua cac items lien tiep.
    Chi tinh cac gap nho (loai bo khoang cach lon giua sections/subsections)
    bang cach lay median cua nua nho hon - tranh gap_max bi phinh boi khoang cach section."""
    ys=[y for _,_,y in no_list]
    if len(ys)<2: return 4.0
    gaps=sorted(ys[i]-ys[i+1] for i in range(len(ys)-1)
                if 0.5<ys[i]-ys[i+1]<25.0)
    if not gaps: return 4.0
    # Lay median cua nua nho hon: day la khoang cach dong thuc (3-4 don vi)
    half=max(1, len(gaps)//2)
    tight=gaps[:half]
    return sum(tight)/len(tight)

def calc_ytols(no_list):
    n=len(no_list); ys=[i[2] for i in no_list]; result=[]
    for i in range(n):
        ga=(ys[i-1]-ys[i]) if i>0   else 999.0
        gb=(ys[i]-ys[i+1]) if i<n-1 else 999.0
        result.append(max(1.5,min(6.0,min(ga,gb)/2.0)))  # max tang tu 4 -> 6
    return result

_PIPE_EXCL = {"PIPE SHOE","PIPE SUPPORT","PIPE CLAMP","PIPE HANGER",
              "PIPE RACK","PIPE GUIDE","PIPE ANCHOR","PIPE CAP"}

@lru_cache(maxsize=8192)
def subsec_from_desc(desc):
    d=desc.upper()
    # --- PIPE when leading modifier is a pipe-making method ---
    if re.match(r'^(SEAMLESS|SMLS|ERW|EFW|HFW|LSAW|SSAW|SAW|WELDED|DRAWN|'
                r'CENTRIFUGAL|CAST|FORGED)[,\s]+PIPE\b', d):
        return "PIPE"
    # --- QUICK COUPLING / COUPLING at start -> FITTINGS (before FLANGE/GASKET) ---
    if re.match(r'^(QUICK\s+COUPLING|(HALF\s+|FULL\s+)?COUPLING|UNION)\b', d):
        return "FITTINGS"
    # --- BUTTERFLY (abbreviated "BUT LP WAF" etc.) -> VALVES ---
    if re.match(r'^(BUT|BUTTERFLY)[,\s]+(VALVE|LP|LUG|WAF|WAFER|GEAR|LEVER|'
                r'HP|MP|DISC|CL|CLASS|EN|API|ASME|ANSI|MSS|150|300|600|900)\b', d):
        return "VALVES / IN-LINE ITEMS"
    # --- Valve type o DAU desc (khong can tu "VALVE" o sau) -> VALVES ---
    # Vi du: "GATE FM END RP, MSS SP-80, ... UNION BONNET, ... HANDWHEEL"
    #        "BALL RB FE, ASME B16.34, ... LEVER OPERATED"
    # Mo ta kieu nay thieu chu "VALVE" tuong minh -> check keyword dau + spec theo sau
    if re.match(r'^(GATE|GLOBE|CHECK|BALL|PLUG|NEEDLE|DIAPHRAGM|ANGLE|'
                r'PISTON|PINCH|KNIFE|SLIDE|FOOT|NON[\s\-]?RETURN|'
                r'SWING\s+CHECK|LIFT\s+CHECK|WAFER\s+CHECK|DUAL\s+PLATE|'
                r'SAFETY\s+RELIEF|PRESSURE\s+RELIEF|BREATHER)\b', d):
        # Xac nhan bang dau hieu valve: spec standard, flange class, van componenent
        if re.search(r'\b(MSS\s*SP|API\s*\d|ASME\s*B16\.34|B16\-34|'
                     r'BONNET|WEDGE|TRIM|STEM|DISC|SEAT|'
                     r'LEVER|HANDWHEEL|GEAR\s+OPERAT|HAND\s+WHEEL|'
                     r'PACK(?:ING|ED)?\s*[:\s]|'
                     r'150\s*LBS|300\s*LBS|600\s*LBS|900\s*LBS|'
                     r'CL\.?\s*\d{3}|CLASS\s*\d{3}|VALVE)\b', d):
            return "VALVES / IN-LINE ITEMS"
    # --- GASKETS (only leading GKT/GASKET; substring fallback after FLANGE) ---
    if re.match(r'^(GASKET[S]?|GKT[S]?|NON[\s\-]?METAL\s+(FLAT\s+)?GKT|'
                r'FLAT\s+GKT|SPIRAL\s+WOUND|RING\s+JOINT|METAL\s+GASKET|'
                r'RTJ\s+GASKET|SHEET\s+GASKET|PTFE\s+GASKET|GRAPHITE\s+GASKET|'
                r'JACKETED\s+GASKET|KAMPROFILE|PACKING)\b', d):
        return "GASKETS"
    # --- Instrument/actuated valve (co cum "INSTRUMENT VALVE") -> INSTRUMENTS ---
    # Phai truoc _RE_VALVE_TAG vi mo ta chua ca tag nhu SDV
    if "INSTRUMENT VALVE" in d or "ACTUATED VALVE" in d: return "INSTRUMENTS"
    # --- Valve tag abbreviations (SDV/MOV/AOV/...) -> INSTRUMENTS ---
    if _RE_VALVE_TAG.search(d): return "INSTRUMENTS"
    # --- "BY / INST" -> supplied by Instrumentation -> INSTRUMENTS (phai truoc VALVES) ---
    if _RE_BY_INST.search(d): return "INSTRUMENTS"
    # --- CONE/TEMPORARY STRAINER -> SPECIALTY ITEMS (tam thoi, khong phai valve thuong truc) ---
    if re.match(r'^(CONE|CONICAL|TEMPORARY|START.?UP)\s+STRAINER', d): return "SPECIALTY ITEMS"
    # --- SPECIALTY ITEMS ---
    if any(k in d for k in [
        "STEAM TRAP",
        "EXPANSION JOINT","FLEX JOINT","BELLOWS","SWIVEL JOINT",
        "RUPTURE DISC","RUPTURE DISK","BURSTING DISC","BURSTING DISK",
        "FLAME ARREST","DETONATION ARREST","DEFLAGRATION ARREST",
        "SPECTACLE BLIND","SPEC. BLIND","BLANKING DISC","BLANKING DISK",
        "PADDLE BLIND","SPADE BLIND","RING SPACER","PIPE SPACER",
        "PIG LAUNCHER","PIG RECEIVER","PIG TRAP","PIGTRAP",
        "STATIC MIXER","INLINE MIXER","IN-LINE MIXER",
        "PULSATION DAMPER","PULSATION DAMPENER","SURGE SUPPRESSOR","SURGE DAMPENER",
        "SIGHT GLASS","SIGHT FLOW","FLOW INDICATOR GLASS",
        "SAMPLE COOLER","SAMPLE POINT",
        "SILENCER","NOISE ATTENUATOR",
        "FLEXIBLE HOSE","HOSE ASSEMBLY",
        "DESUPERHEATER","EJECTOR","EDUCTOR",
        "PIPE SEAL","LINK SEAL",
    ]):
        return "SPECIALTY ITEMS"
    # --- VALVES / IN-LINE ITEMS ---
    if any(k in d for k in ["VALVE","STRAINER","FILTER","ACTUATOR","IN-LINE",
                             "Y-TYPE","BUTTERFLY","NEEDLE VALVE","PLUG VALVE",
                             "RELIEF VALVE","SAFETY VALVE","CONTROL VALVE",
                             "PRESSURE REGUL","DBB"]):
        return "VALVES / IN-LINE ITEMS"
    # --- INSTRUMENTS ---
    if any(k in d for k in ["INDICATOR","TRANSMITTER","FLOW METER","INSTRUMENT",
                             "THERMOWELL","SENSOR","LEVEL GAUGE","ORIFICE PLATE",
                             "PRESSURE GAUGE","THERMOMETER","MANOMETER","FLOW ELEMENT",
                             "ROTAMETER","VORTEX","CORIOLIS","TEMP. GAUGE","TEMP GAUGE",
                             "PRESSURE TRANSMITTER","LEVEL TRANSMITTER","PROBE",
                             "AIR CHAMBER","ACCUMULATOR","CONDENSATE POT","CORROSION PROBE"]):
        return "INSTRUMENTS"
    if "ORIFICE FLANGE" in d or "ORIFICE FITTING" in d: return "INSTRUMENTS"
    if "GAUGE GLASS" in d or "SIGHT GLASS" in d: return "INSTRUMENTS"
    # --- FITTINGS ---
    if any(k in d for k in ["ELBOW","REDUCER","COUPLING","UNION",
                             "RETURN BEND","NIPPLE","OLET","SWAGE","SOCKOLET",
                             "WELDOLET","THREADOLET","LATROLET","BARRED TEE",
                             "STUB END","LAP JOINT","CONCENTRIC","ECCENTRIC",
                             "HALF COUPL","PIPE CAP","BOSS","PLUG","BUSHING",
                             "CAP END","SWEEPOLET","FLEXOLET","INTEGRALLY REINF",
                             "NOZZLE","OUTLET","INSERT","STREET ELBOW","LONG RADIUS",
                             "SHORT RADIUS","FULL PORT","HALF PORT",
                             "NIPOFLANGE","NIPOLET","NIPOFLANGET"]):
        return "FITTINGS"
    if _RE_TEE.search(d):   return "FITTINGS"
    if _RE_CAP_START.match(d) or d=="CAP": return "FITTINGS"
    if _RE_CROSS.search(d): return "FITTINGS"
    # --- BOLTS (priority): desc starting with a bolt-material -> BOLTS, even
    # when "FLANGE" appears later in the text (e.g. bolts spec'd with their
    # mating flange). U-BOLT excluded -> handled in SUPPORTS priority below.
    # Also accepts "PIPE (GUIDE|CLAMP|SHOE|SUPPORT|HANGER|ANCHOR)" prefix.
    _db = re.sub(r'^PIPE\s+(GUIDE|CLAMP|SHOE|SUPPORT|HANGER|ANCHOR|RACK)\s+', '', d)
    if _RE_BOLT_HEAD.match(_db) and not _RE_U_BOLT.search(d):
        return "BOLTS"
    # --- SUPPORTS (priority): desc starting with a clamp/support word ->
    # SUPPORTS, even if "FLANGE" appears later in the description.
    # Ex: "U-CLAMP WELDNECK FLANGE, ..." -> SUPPORTS (the clamp is the item).
    if _RE_SUP_HEAD.match(d):
        return "SUPPORTS"
    # --- FLANGES ---
    if (_RE_FLANGE_ST.match(d) or
        ("FLANGE" in d and not any(k in d for k in ["PIPE FLANGE","ORIFICE FLANGE",
                                                     "FLANGELET","NIPOFLANGE","NIPOFLANGET"]))):
        return "FLANGES"
    # --- GASKETS fallback (substring "GASKET"/"GKT" after FLANGE/VALVE checks) ---
    if "GASKET" in d or "PACKING" in d or "RING JOINT" in d or " GKT" in d:
        return "GASKETS"
    # --- GASKETS RTJ (sau FLANGES) ---
    if "RTJ" in d: return "GASKETS"
    # --- BOLTS ---
    if _RE_ANCH_BOLT.search(d): return "BOLTS"
    if not _RE_U_BOLT.search(d):
        if (_RE_BOLT_KW.search(d) or
            any(k in d for k in ["FASTENER","CAP SCREW","MACHINE BOLT","LOCK NUT",
                                  "SPRING WASHER","FLAT WASHER"])):
            return "BOLTS"
    # --- SUPPORTS ---
    if any(k in d for k in ["PIPE SUPPORT","PIPE CLAMP","PIPE SHOE","PIPE HANGER",
                             "HANGER","SUPPORT SHOE","U-BOLT","U BOLT","SPRING HANGER",
                             "SNUBBER","ROD HANGER","VARIABLE SPRING",
                             "CONSTANT HANGER","DUMMY LEG","TRUNNION","WEAR PAD",
                             "LIFTING LUG","STRUCTURAL SUPPORT","GUIDE SHOE",
                             "SLIDE SHOE","FIXED SHOE","LINE STOP","PIPE GUIDE",
                             "PIPE ANCHOR","SPRING SUPPORT","VIBRATION DAMPER",
                             "SWAY BRACE","STRUT","CLAMP","SADDLE"]):
        return "SUPPORTS"
    if _RE_SUP_START.match(d): return "SUPPORTS"
    if _RE_SUP_WB.search(d):   return "SUPPORTS"
    if _RE_GUIDE_WB.search(d): return "SUPPORTS"
    # --- PIPE ---
    # Accept PIPE anywhere in the description (start, middle, end)
    # e.g. "PIPE, SMLS, A106..." or "SEAMLESS PIPE A106" or "ERW PIPE API 5L"
    _pipe_excl=any(k in d for k in _PIPE_EXCL)
    if not _pipe_excl:
        if "PIPE" in d or re.match(r'^TUBE[\s,;]',d) or "TUBING" in d:
            return "PIPE"
    return None

def detect_subsec_map(mto_texts,no_list,x_desc,x_no,extra_texts=None,row_gap=4.0):
    """Tim cac subsection headers trong bang MTO.
    Tim tren ca mto_texts va extra_texts (frozen layers).
    Nguyen tac: subsection header phai o TREN item (hy >= py).
    Header gan nhat o tren se quyet dinh subsection cua item.
    Tra ve {round(y,1): (subsec_str, dist_float)}."""
    seen=set()
    headers=[]
    combined=list(mto_texts)+(extra_texts or [])
    for txt,x,y in combined:
        tv=txt.strip()
        h=tv.rstrip(':').strip()
        canonical=_SUBSEC_CANON.get(_norm_subsec(h))
        if canonical:
            key=(round(y,1),canonical)
            if key not in seen:
                seen.add(key); headers.append((y,canonical))
    headers.sort(key=lambda h:-h[0])
    print(f"    [detect_subsec] headers found: {[(round(y,2),h) for y,h in headers]}")
    # Tolerance nho de xu ly truong hop header hoi thap hon item 1 chut (lech font)
    tiny_below=max(2.0, row_gap*0.5)
    result={}
    for _,px,py in no_list:
        # Uu tien: tim header o TREN item (hy >= py) -> gan nhat
        best_sub,best_d="OTHERS",999
        for hy,htxt in headers:
            if hy>=py:
                d=hy-py
                if d<best_d: best_sub,best_d=htxt,d
        # Fallback: neu khong co header nao o tren, chap nhan header thap hon mot chut
        if best_sub=="OTHERS":
            for hy,htxt in headers:
                if py-tiny_below<=hy<py:
                    d=py-hy
                    if d<best_d: best_sub,best_d=htxt,d
        result[round(py,1)]=(best_sub,best_d)
    return result

def get_unit(desc,qty):
    du=desc.upper()
    if any(k in du for k in ["STUD BOLT"," BOLT ","BOLTS C/W","STUD BOLTS"]): return "SET"
    # PIPE unit = M: accept "PIPE" anywhere in description
    _not_pipe_support=not any(k in du for k in ["PIPE SHOE","PIPE CLAMP","PIPE SUPPORT",
                                                  "PIPE HANGER","PIPE GUIDE","PIPE ANCHOR","PIPE CAP"])
    if _not_pipe_support and ("PIPE" in du or "TUBING" in du):
        return "M"
    return "EA"

def parse_qty_dxf(raw):
    """Tach phan so va don vi tu qty string trong ban ve.
    Vi du: '2.0M' -> ('2.0', 'M'), '1.5 M' -> ('1.5', 'M'), '40' -> ('40', None)."""
    m=_QTY_UNIT_RE.match((raw or "").strip())
    if m: return m.group(1), m.group(2).upper()
    return (raw or "").strip(), None

def is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol=8.0):
    """Kiem tra xem text co phai la item number khong.
    no_xtol: dung sai x thich ung theo do rong cot."""
    tv=txt.strip()
    if not tv.isdigit(): return False
    if abs(x-x_no)>no_xtol: return False
    if abs(x-x_size)<no_xtol or abs(x-x_qty)<no_xtol: return False
    if x_item and abs(x-x_item)<no_xtol: return False
    return True

_BOM_HEADING_RE = re.compile(r'BILL\s+OF\s+MATERIAL', re.IGNORECASE)
_BOM_ID_LABELS  = {"ID","NO","NO.","ITEM","ITEM NO","S/N"}
_BOM_QTY_LABELS = {"QTY","QUANTITY","QTY."}
_BOM_ND_LABELS  = {"ND","NPS","DN","SIZE","BORE","NOM SIZE","N.S.","INCH","MM","DIA"}
_BOM_DESC_LABELS= {"DESCRIPTION","COMPONENT DESCRIPTION","DESC","COMP. DESC"}
_BOM_CODE_LABELS= {"COMMODITY CODE","ITEM CODE","CATALOG","MAT CODE","CODE"}

def _find_bom_layer(all_texts):
    """Tim layer chua bang BILL OF MATERIALS."""
    for layer,txt,x,y in all_texts:
        if _BOM_HEADING_RE.search(txt):
            return layer
    return None

def _parse_dxf_no_hfilter(filepath, layer_name):
    """Doc lai DXF nhung KHONG ap dung hline-filter cho layer chi dinh.
    Dung khi AutoCAD TABLE co duong ke ngang trung y voi text data."""
    raw=None
    for enc in ["utf-8","cp1252","latin-1"]:
        try:
            with open(filepath,"r",encoding=enc,errors="replace") as f: raw=f.read()
            break
        except: pass
    if not raw: return []
    lines=raw.replace('\r\n','\n').replace('\r','\n').split('\n')
    texts=[]; i=0
    while i<len(lines)-1:
        try:
            code=int(lines[i].strip()); etype=lines[i+1].strip()
            if code==0 and etype in ("TEXT","MTEXT"):
                layer=""; txt=""; x=0.0; y=0.0; j=i+2
                while j<len(lines)-1:
                    try:
                        c2=int(lines[j].strip()); v2=lines[j+1].strip()
                        if   c2==8:  layer=v2
                        elif c2==1:  txt=v2
                        elif c2==3:  txt=txt+v2
                        elif c2==10: x=float(v2)
                        elif c2==20: y=float(v2)
                        elif c2==0:  break
                    except: pass
                    j+=2
                # strip MTEXT formatting
                txt=_RE_MFMT.sub("",txt); txt=_RE_MBRC.sub("",txt).strip()
                if _RE_MK.search(txt):
                    txt=_RE_MK_SP.sub("",txt); txt=_RE_MK_TL.sub("",txt).strip()
                    if len(txt)<3: i+=2; continue
                if txt and layer==layer_name:
                    texts.append((layer,txt,x,y))
        except: pass
        i+=2
    return texts

def _detect_bom_cols(header_row):
    """Xac dinh toa do X cua tung cot tu dong header."""
    x_id=x_qty=x_nd=x_desc=x_code=None
    for txt,x,y in header_row:
        u=txt.strip().upper()
        if u in _BOM_ID_LABELS   and x_id   is None: x_id=x
        if u in _BOM_QTY_LABELS  and x_qty  is None: x_qty=x
        if u in _BOM_ND_LABELS   and x_nd   is None: x_nd=x
        if u in _BOM_DESC_LABELS and x_desc is None: x_desc=x
        if u in _BOM_CODE_LABELS and x_code is None: x_code=x
    return x_id,x_qty,x_nd,x_desc,x_code

def extract_bom_table(all_texts, source_name, filepath=None):
    """Fallback: trich xuat tu bang BILL OF MATERIALS (AutoCAD TABLE / Isometric style).
    Bao gom: ID, QTY, ND (size), DESCRIPTION, COMMODITY CODE.
    Ket qua tra ve list item dict tuong tu extract_mto.
    filepath: duong dan file DXF goc de doc lai khong qua hline-filter."""
    bom_layer=_find_bom_layer(all_texts)
    if not bom_layer:
        return []
    # Doc lai layer Table KHONG qua hline-filter (tranh mat rows bi ke ngang xoa)
    if filepath:
        raw_bom=_parse_dxf_no_hfilter(filepath, bom_layer)
        bom=[(txt,x,y) for layer,txt,x,y in raw_bom
             if _BOM_HEADING_RE.search(txt) is None]
        print(f"    [BOM] Re-read {len(bom)} texts (no hline filter)")
    else:
        bom=[(txt,x,y) for layer,txt,x,y in all_texts
             if layer==bom_layer and _BOM_HEADING_RE.search(txt) is None]
    if not bom:
        return []
    # Tim dong header (chua "DESCRIPTION")
    y_hdr=None
    for txt,x,y in bom:
        if txt.strip().upper() in _BOM_DESC_LABELS:
            if y_hdr is None or y>y_hdr: y_hdr=y
    if y_hdr is None:
        print("    [BOM] Khong tim thay header row"); return []
    header_row=[(txt,x,y) for txt,x,y in bom if abs(y-y_hdr)<5.0]
    x_id,x_qty,x_nd,x_desc,x_code=_detect_bom_cols(header_row)
    if x_desc is None:
        print("    [BOM] Khong detect duoc cot DESC"); return []
    if x_id   is None: x_id  =min(x for _,x,_ in bom)
    if x_qty  is None: x_qty =x_id+30.0
    if x_nd   is None: x_nd  =x_id+60.0
    # x_desc tu header co the la tam o merged cell — override bang vi tri data thuc te
    # Tim leftmost text trong data rows co x > x_nd+2 va khong phai so/skip
    _SKIP_HDR={"DESCRIPTION","COMMODITY CODE","ITEM CODE","ID","QTY","ND","LENGTH",
               "BILL OF MATERIALS","CUT PIECE LIST","CUT PIPE LIST"}
    _data_desc_xs=[x for txt,x,y in bom
                   if y<y_hdr-2.0 and x>x_nd+2.0
                   and not txt.strip().isdigit()
                   and txt.strip().upper() not in _SKIP_HDR
                   and (x_code is None or x<x_code-5.0)]
    if _data_desc_xs:
        x_desc=min(_data_desc_xs)
    print(f"    [BOM] Layer={bom_layer!r} ID={x_id:.1f} QTY={x_qty:.1f} ND={x_nd:.1f} DESC={x_desc:.1f}"
          +(f" CODE={x_code:.1f}" if x_code else ""))
    # FIX: Luon dung filename lam line_no (source_name) - tranh find_lineno
    # nhat nham filepath UNC hoac cross-reference line number cua ban ve khac.
    _non_bom_3=[(t,x,y) for l,t,x,y in all_texts if l!=bom_layer]
    _non_bom_4=[(l,t,x,y) for l,t,x,y in all_texts if l!=bom_layer]
    title_lineno=find_lineno(_non_bom_3, _non_bom_4)
    line_no=_dwg_name_to_lineno(source_name)
    if title_lineno != 'UNKNOWN':
        print(f"    [BOM] Line (title block): {title_lineno}")
    print(f"    [BOM] Line (su dung tu filename): {line_no}")
    # id_xtol nho de tranh nham voi CUT PIECE LIST (x_id khac nhau)
    id_xtol=max(4.0, abs(x_qty-x_id)*0.35) if x_qty else 8.0
    # Chi lay y cua dong co ID thuc su cua BOM
    data_ys=sorted(set(round(y,1) for txt,x,y in bom
                        if y<y_hdr-2.0 and txt.strip().isdigit() and abs(x-x_id)<id_xtol),
                   reverse=True)
    col_xs=sorted(filter(None,[x_id,x_qty,x_nd,x_desc,x_code]))
    xtol=max(8.0, min(20.0, (col_xs[1]-col_xs[0])*0.45)) if len(col_xs)>=2 else 15.0
    SKIP_TEXTS={"CUT PIECE LIST","CUT PIPE LIST","ID","QTY","ND","LENGTH","DESCRIPTION",
                "COMMODITY CODE","ITEM CODE"}
    _LEN_PAT=re.compile(r'^[0-9]+(\.[0-9]+)?\s*(MM|M|CM|IN|FT|INCH)$',re.IGNORECASE)
    items=[]
    overlap_rows=0
    for dy in data_ys:
        row_txts=[(txt,x,y) for txt,x,y in bom if abs(y-dy)<4.0]
        # FIX: ban ve co the co NHIEU bang BOM chong len nhau tai cung toa do
        # (luu trong DWG nhu duplicate blocks). Khi do tai moi cot se co N text
        # trung vi tri. Phai emit N items rieng biet, pair theo thu tu xuat hien.
        id_cands =[t.strip() for t,x,_ in row_txts
                   if t.strip().isdigit() and abs(x-x_id)<id_xtol]
        if not id_cands: continue
        # qty: uu tien x gan x_qty va xa x_id (tranh CUT PIECE ID)
        qty_list =[(t.strip(),x) for t,x,_ in row_txts
                   if abs(x-x_qty)<xtol and abs(x-x_qty) < abs(x-x_id)]
        qty_list =[t for t,_ in qty_list]  # giu thu tu xuat hien
        # Size (ND): phai xa cac cot khac (x_id, x_qty, x_desc) hon x_nd
        # de tranh nham voi desc text (vi x_desc co the rat gan x_nd).
        nd_list  =[t.strip() for t,x,_ in row_txts
                   if abs(x-x_nd)<xtol
                   and abs(x-x_nd) < abs(x-x_qty)
                   and abs(x-x_nd) < abs(x-x_desc)
                   and abs(x-x_nd) < abs(x-x_id)
                   and t.strip()!=id_cands[0]]
        # Desc list: DEDUP bang (x, text); giu thu tu xuat hien
        desc_list_raw=[(t,x) for t,x,_ in row_txts
                       if x>=x_desc-5.0 and t.strip().upper() not in SKIP_TEXTS
                       and not t.strip().isdigit()
                       and not _LEN_PAT.match(t.strip())
                       and abs(x-x_nd)>5.0]
        if x_code:
            desc_list_raw=[(t,x) for t,x in desc_list_raw if x<x_code-5.0]
        # Group desc texts: moi "bang BOM" la 1 item. Neu nhieu text co cung
        # cum x_desc (trong khoang nho), day la overlap -> tach rieng.
        # Phan biet cluster X: group cac x gan nhau (cluster width ~xtol/3)
        # Neu 2 text cung x_cluster -> overlap.
        desc_by_cluster = {}  # cluster_x_rounded -> [text, text, ...] in order
        cluster_step = max(3.0, xtol/3.0)
        for t,x in desc_list_raw:
            ck = round(x/cluster_step)*cluster_step
            desc_by_cluster.setdefault(ck, []).append(t)
        # So luong items overlap = max so text trong 1 cluster
        n_items = max((len(v) for v in desc_by_cluster.values()), default=0)
        if n_items == 0:
            continue
        if n_items > 1:
            overlap_rows += 1
        # Item code
        ic_list=[]
        if x_code:
            ic_list=[t.strip() for t,x,_ in row_txts if abs(x-x_code)<xtol]
        # Build n_items items
        for i in range(n_items):
            # pt: lay pt[i] neu co, else pt[0]
            pt = id_cands[i] if i<len(id_cands) else id_cands[0]
            qty_raw = qty_list[i] if i<len(qty_list) else (qty_list[0] if qty_list else "")
            q,q_unit = parse_qty_dxf(qty_raw)
            size = nd_list[i] if i<len(nd_list) else (nd_list[0] if nd_list else "")
            # Desc: trong moi cluster, chon text thu i (neu co); concat cac cluster
            # theo thu tu cluster_x (tu trai sang phai).
            desc_parts=[]
            for ck in sorted(desc_by_cluster.keys()):
                lst = desc_by_cluster[ck]
                if i < len(lst):
                    desc_parts.append(lst[i])
                elif len(lst)==1:
                    # Cluster chi co 1 text -> dung chung cho moi item
                    desc_parts.append(lst[0])
            desc=" ".join(desc_parts).strip()
            if not desc: continue
            ic = ic_list[i] if i<len(ic_list) else (ic_list[0] if ic_list else "")
            subsec=subsec_from_desc(desc) or "OTHERS"
            unit=q_unit or get_unit(desc,q)
            items.append({"line":line_no,"pt":pt,"desc":desc,"size":size,
                          "qty":q,"unit":unit,"section":"FABRICATION MATERIALS",
                          "subsec":subsec,"item_code":ic,"source":source_name})
    if overlap_rows:
        print(f"    [BOM] Phat hien {overlap_rows} dong co BOM table chong len nhau")
    print(f"    [BOM] {len(items)} muc")
    return items


def extract_mto(filepath, orig_name=None):
    name = orig_name or os.path.basename(filepath)
    print(f"\n  [{name}]")
    all_texts = parse_dxf(filepath)
    if not all_texts: return []
    mto_layer = find_mto_layer(all_texts)
    if not mto_layer:
        print(f"    CANH BAO: Khong tim thay FABRICATION MATERIALS — thu BILL OF MATERIALS fallback...")
        return extract_bom_table(all_texts, name, filepath=filepath)
    mto = [(txt,x,y) for layer,txt,x,y in all_texts if layer==mto_layer]
    print(f"    Layer: {mto_layer!r} | {len(mto)} texts")
    cols = detect_cols(mto)
    if not cols:
        print(f"    LOI: Khong detect duoc cau truc cot — thu BOM fallback...")
        return extract_bom_table(all_texts, name, filepath=filepath)
    x_no,x_desc,x_size,x_qty,x_item = cols
    print(f"    Cot: NO={x_no:.1f} DESC={x_desc:.1f} SIZE={x_size:.1f} QTY={x_qty:.1f}"
          +(f" ITEM={x_item:.1f}" if x_item else ""))
    # Tim section headers tren ca mto_texts va all_texts (xu ly frozen layers)
    y_fab,y_erec = detect_sections(mto, all_texts)
    y_top,y_bot  = detect_y_range(mto,y_fab)
    print(f"    Y: {y_bot:.1f}-{y_top:.1f} FAB={y_fab:.1f} EREC={y_erec:.1f}")
    # FIX: Luon dung filename -> tranh find_lineno nhat nham cross-reference
    # cua ban ve khac (vi du ban ve X co cau chu thich "continued to Y" thi
    # find_lineno co the pick line number cua Y thay vi X, lam sai attribution).
    line_no = _dwg_name_to_lineno(name)
    drawing_lineno = find_lineno(mto, all_texts)
    if drawing_lineno != 'UNKNOWN':
        print(f"    Line (title block): {drawing_lineno}")
    print(f"    Line (su dung tu filename): {line_no}")
    # Tinh dung sai x thich ung theo col_sep
    col_sep = abs(x_size - x_no)
    no_xtol = min(max(3.0, col_sep * 0.15), 12.0)
    col_xtol= min(max(8.0, col_sep * 0.25), 20.0)
    no_list=[(txt.strip(),x,y) for txt,x,y in mto
             if is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol) and y_bot<y<y_top]
    no_list.sort(key=lambda t:-t[2])
    print(f"    Muc: {len(no_list)} | col_sep={col_sep:.1f} no_xtol={no_xtol:.1f} xtol={col_xtol:.1f}")
    # Fallback 1: tim PT numbers tren toan bo all_texts (xu ly layer khac)
    if not no_list:
        print(f"    [fallback1] Tim tren tat ca {len(all_texts)} texts...")
        _all_xy2=[(txt,x,y) for _,txt,x,y in all_texts]
        no_list=[(txt.strip(),x,y) for txt,x,y in _all_xy2
                 if is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol) and y_bot<y<y_top]
        no_list.sort(key=lambda t:-t[2])
        if no_list:
            mto = _all_xy2
            print(f"    [fallback1] Tim duoc: {len(no_list)}")

    # Fallback 2: phat hien offset toa do (AutoCAD DXFOUT doi khi xuat data rows
    # voi toa do khac header do block definitions dung local coordinates)
    if not no_list:
        print(f"    [fallback2] Thu phat hien offset toa do...")
        _all_xy2=[(txt,x,y) for _,txt,x,y in all_texts]
        # Tim tat ca so nguyen hop le trong pham vi Y
        _digs=[(txt.strip(),x,y) for txt,x,y in _all_xy2
               if txt.strip().isdigit() and y_bot<y<y_top
               and 0 < int(txt.strip()) <= 500]
        if _digs:
            _x_buckets=Counter(round(x/10)*10 for _,x,_ in _digs)
            _best_bucket=max(_x_buckets, key=_x_buckets.get)
            # Lay items trong best bucket + bucket ke can (20 don vi)
            _cluster=[x for _,x,_ in _digs if abs(round(x/10)*10-_best_bucket)<=10]
            actual_x_no=sum(_cluster)/len(_cluster) if _cluster else x_no
            # Tinh spread thuc te cua cluster -> dung lam tolerance ketat hon
            _spread=(max(_cluster)-min(_cluster)) if len(_cluster)>1 else 0
            _tight_tol=max(3.0, _spread+2.0)  # tol ketat theo spread cluster
            offset=actual_x_no-x_no
            print(f"    [fallback2] Cluster x={actual_x_no:.1f} spread={_spread:.1f} tol={_tight_tol:.1f} offset={offset:.1f}")
            if abs(offset)>15.0:
                # Dieu chinh tat ca cot theo offset
                x_no2=actual_x_no
                x_desc2=x_desc+offset; x_size2=x_size+offset
                x_qty2=x_qty+offset
                x_item2=(x_item+offset) if x_item else None
                # Dung tolerance ketat de tranh nham so kich thuoc/so khac
                no_list2=[(txt.strip(),x,y) for txt,x,y in _all_xy2
                          if is_ptno(txt,x,x_no2,x_size2,x_qty2,x_item2,_tight_tol)
                          and y_bot<y<y_top]
                no_list2.sort(key=lambda t:-t[2])
                print(f"    [fallback2] Sau offset: {len(no_list2)} items")
                if no_list2:
                    no_list=no_list2; mto=_all_xy2
                    x_no,x_desc,x_size,x_qty,x_item=x_no2,x_desc2,x_size2,x_qty2,x_item2
                    col_sep=abs(x_size-x_no)
                    no_xtol=_tight_tol
                    col_xtol=min(max(8.0,col_sep*0.25),20.0)
                    print(f"    Cot sau offset: NO={x_no:.1f} DESC={x_desc:.1f} SIZE={x_size:.1f} QTY={x_qty:.1f}")

    # Fallback 3: thu detect_cols lai tren toan bo all_texts (khac layer voi cot rieng)
    if not no_list:
        print(f"    [fallback3] Thu detect_cols tren tat ca layers...")
        _all_xy2=[(txt,x,y) for _,txt,x,y in all_texts]
        cols2=detect_cols(_all_xy2)
        if cols2 and cols2!=cols:
            xn2,xd2,xs2,xq2,xi2=cols2
            no_xtol2=min(max(3.0,abs(xs2-xn2)*0.15),12.0)
            no_list2=[(txt.strip(),x,y) for txt,x,y in _all_xy2
                      if is_ptno(txt,x,xn2,xs2,xq2,xi2,no_xtol2) and y_bot<y<y_top]
            no_list2.sort(key=lambda t:-t[2])
            print(f"    [fallback3] detect_cols={cols2} -> {len(no_list2)} items")
            if no_list2:
                no_list=no_list2; mto=_all_xy2
                x_no,x_desc,x_size,x_qty,x_item=xn2,xd2,xs2,xq2,xi2
                col_sep=abs(x_size-x_no)
                no_xtol=min(max(3.0,col_sep*0.15),12.0)
                col_xtol=min(max(8.0,col_sep*0.25),20.0)
    if not no_list: return []
    ytols   = calc_ytols(no_list)
    row_gap = calc_row_gap(no_list)
    print(f"    row_gap={row_gap:.2f}")
    _all_xy = [(txt,x,y) for _,txt,x,y in all_texts]
    subsec_map = detect_subsec_map(mto,no_list,x_desc,x_no,
                                   extra_texts=_all_xy,row_gap=row_gap)
    _scnts={}
    for (sv,sd) in subsec_map.values(): _scnts[sv]=_scnts.get(sv,0)+1
    print(f"    Subsec: {_scnts}")
    subsec_dist_tol = max(25.0, row_gap * 6.0)
    items=[]
    for i,(no,nx,ny) in enumerate(no_list):
        yt=ytols[i]
        d1=(find_nearest(mto,x_desc,ny,yt,xtol=col_xtol) or "").strip()
        d2=(find_cont(mto,x_desc,ny,d1,no_list,x_no,
                      xtol=col_xtol,row_gap=row_gap) or "").strip()
        s1=(find_nearest(mto,x_size,ny,yt,xtol=col_xtol) or "").strip()
        q_raw=(find_nearest(mto,x_qty,ny,yt,xtol=col_xtol) or "").strip()
        q,q_unit=parse_qty_dxf(q_raw)   # tach so va don vi (vi du "2.0M" -> "2.0","M")
        ic=((find_nearest(mto,x_item,ny,yt,xtol=col_xtol) or "") if x_item else "").strip()
        full_desc=(d1+" / "+d2) if d2 else d1
        sec="FABRICATION MATERIALS" if ny>=y_erec else "ERECTION MATERIALS"
        h_subsec,h_dist=subsec_map.get(round(ny,1),("OTHERS",999))
        ds=subsec_from_desc(full_desc)
        if ds:
            subsec=ds  # description classification wins when available
        elif h_dist<=subsec_dist_tol:
            subsec=h_subsec  # header fallback when desc can't classify
        else:
            subsec="OTHERS"
        items.append({
            "line":line_no,"pt":no,"desc":full_desc,"size":s1,
            "qty":q,"unit":(q_unit or get_unit(full_desc,q)),"section":sec,
            "subsec":subsec,
            "item_code":ic,"source":name,
        })
    # --- Trich xuat them tu bang NEW MATERIALS (neu co) ---
    nm_items = extract_new_materials(all_texts, line_no, name)
    if nm_items:
        print(f"    New Materials: {len(nm_items)} muc")
        items.extend(nm_items)
    return items

def extract_new_materials(all_texts, line_no, source_name):
    """Trich xuat items tu bang 'NEW MATERIALS' neu ton tai trong ban ve."""
    nm_headings = [(layer,txt,x,y) for layer,txt,x,y in all_texts
                   if "NEW MATERIALS" in txt.upper()
                   and "FABRICATION" not in txt.upper()
                   and "ERECTION" not in txt.upper()]
    if not nm_headings:
        return []
    results = []
    for (nm_layer, nm_txt, nm_x, nm_y) in nm_headings:
        scan_texts = [(txt,x,y) for layer,txt,x,y in all_texts
                      if layer == nm_layer and y <= nm_y + 5 and y >= nm_y - 240]
        if len(scan_texts) < 3:
            continue
        cols = detect_cols(scan_texts)
        if not cols:
            continue
        x_no,x_desc,x_size,x_qty,x_item = cols
        col_sep = abs(x_size - x_no)
        no_xtol = min(max(3.0, col_sep * 0.15), 12.0)
        col_xtol= min(max(8.0, col_sep * 0.25), 20.0)
        sample_nos = [(txt.strip(),x,y) for txt,x,y in scan_texts
                      if is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol)
                      and y <= nm_y + 2 and y >= nm_y - 240]
        sample_nos.sort(key=lambda t:-t[2])
        row_gap = calc_row_gap(sample_nos) if len(sample_nos)>=2 else 4.0
        y_top = nm_y + 2
        y_bot = nm_y - max(120.0, row_gap * 30)
        nm_texts = [(txt,x,y) for txt,x,y in scan_texts if y >= y_bot]
        no_list = [(txt.strip(),x,y) for txt,x,y in nm_texts
                   if is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol) and y_bot<y<y_top]
        no_list.sort(key=lambda t: -t[2])
        if not no_list:
            continue
        ytols = calc_ytols(no_list)
        row_gap = calc_row_gap(no_list)
        subsec_map = detect_subsec_map(nm_texts, no_list, x_desc, x_no, row_gap=row_gap)
        item_xtol = col_xtol
        if x_item and abs(x_item - x_size) < col_xtol:
            item_xtol = max(4.0, abs(x_item - x_size) * 0.6)
        for idx,(no,nx,ny) in enumerate(no_list):
            yt = ytols[idx]
            d1 = (find_nearest(nm_texts,x_desc,ny,yt,xtol=col_xtol) or "").strip()
            d2 = (find_cont(nm_texts,x_desc,ny,d1,no_list,x_no,
                            xtol=col_xtol,row_gap=row_gap) or "").strip()
            s1 = (find_nearest(nm_texts,x_size,ny,yt,xtol=col_xtol) or "").strip()
            q_raw = (find_nearest(nm_texts,x_qty,ny,yt,xtol=col_xtol) or "").strip()
            q,q_unit = parse_qty_dxf(q_raw)
            ic = ((find_nearest(nm_texts,x_item,ny,yt,xtol=item_xtol) or "") if x_item else "").strip()
            full_desc = (d1+" / "+d2) if d2 else d1
            if not full_desc:
                continue
            h_sub,h_dist=subsec_map.get(round(ny,1),("OTHERS",999))
            ds=subsec_from_desc(full_desc)
            subsec=ds if ds else h_sub
            results.append({
                "line":line_no,"pt":no,"desc":full_desc,"size":s1,
                "qty":q,"unit":(q_unit or get_unit(full_desc,q)),"section":"NEW MATERIALS",
                "subsec":subsec,
                "item_code":ic,"source":source_name,
            })
    return results

def st(cell,bold=False,sz=9,fc=None,bg=None,h="left",wrap=False,indent=0):
    cell.font=_font(bold,sz,fc)
    if bg and bg!="00000000": cell.fill=_fill(bg)
    cell.alignment=_align(h,wrap,indent)
    cell.border=_BDR

def calculate_row_height(desc="", item_code="", line_numbers="", wd_desc=62, wd_item=25, wd_lines=40):
    desc_lines = max(1, -(-len(desc)//wd_desc)) if desc else 1
    item_lines = max(1, -(-len(item_code)//wd_item)) if item_code else 1
    if line_numbers and '\n' in line_numbers:
        lines_lines = line_numbers.count('\n') + 1
    elif line_numbers:
        lines_lines = max(1, -(-len(line_numbers)//wd_lines))
    else:
        lines_lines = 1
    max_lines = max(desc_lines, item_lines, lines_lines)
    calculated_height = max_lines * 14 + (2 if max_lines > 1 else 0)
    return max(14, min(calculated_height, 200))

def _make_ws(wb, has_item, is_merged):
    ws=wb.active; ws.title="MTO"
    if is_merged:
        # LINE NUMBERS col: 40 de hien thi du ten ban ve
        if has_item: 
            cols=list(zip("ABCDEFGH",[7, 75, 16, 10, 8, 20, 25, 40]))
        else:        
            cols=list(zip("ABCDEFG", [7, 75, 16, 10, 8, 20, 40]))
    else:
        if has_item: 
            cols=list(zip("ABCDEFG",[7, 75, 16, 10, 8, 20, 25]))
        else:        
            cols=list(zip("ABCDEF", [7, 75, 16, 10, 8, 20]))
    for col,w in cols: ws.column_dimensions[col].width=w
    return ws, chr(64+len(cols)), has_item

def write_xlsx(all_items, out_path, source_files, title="MATERIAL TAKE-OFF (MTO)"):
    has_item = any(i.get("item_code","") for i in all_items)
    wb=openpyxl.Workbook()
    ws,last,_ = _make_ws(wb,has_item,False)
    if has_item:
        hdrs=["PT NO","COMPONENT DESCRIPTION","NOM. SIZE (MM/INCH)","QTY","UNIT","SECTION","ITEM CODE"]
        alns=["center","center","center","center","center","center","left"]
    else:
        hdrs=["PT NO","COMPONENT DESCRIPTION","NOM. SIZE (MM/INCH)","QTY","UNIT","SECTION"]
        alns=["center","center","center","center","center","center"]
    row=1
    lines=list(OrderedDict.fromkeys(i["line"] for i in all_items))
    ws.merge_cells(f"A{row}:{last}{row}")
    c=ws.cell(row=row,column=1,value=title)
    st(c,bold=True,sz=13,fc=C_TITLE,h="center"); ws.row_dimensions[row].height=24; row+=1
    ln_grouped,_=_fmt_linenos(lines)
    ln_txt="LINE NUMBER(S):\n"+ln_grouped
    ws.merge_cells(f"A{row}:{last}{row}")
    c=ws.cell(row=row,column=1,value=ln_txt)
    st(c,bold=True,sz=10,bg=C_LINE_BG,h="left",wrap=True)
    n_vis=ln_txt.count('\n')+1  # dem tat ca dong hien thi thuc te
    ws.row_dimensions[row].height=max(16,min(n_vis*14,80)); row+=1
    for j,(h,a) in enumerate(zip(hdrs,alns),1):
        c=ws.cell(row=row,column=j,value=h)
        st(c,bold=True,sz=10,fc=C_HDR_FG,bg=C_HDR_BG,h=a,wrap=True)
    ws.row_dimensions[row].height=30; row+=1
    _ALWAYS_EREC={"GASKETS","BOLTS","SPECIALTY ITEMS","INSTRUMENTS","VALVES / IN-LINE ITEMS"}
    fab=[]; erec=[]
    for _i in all_items:
        _sub=_i.get("subsec",""); _du=_i.get("desc","").upper()
        # FLANGES: WN/SO/SW -> luon FAB; BLIND -> luon EREC (ap truoc section)
        if _sub == "FLANGES":
            (erec if "BLIND" in _du else fab).append(_i); continue
        _sec=_i.get("section","").upper()
        if "ERECTION" in _sec:
            erec.append(_i)
        elif "NEW MATERIALS" in _sec:
            (erec if _is_erec_item(_i) else fab).append(_i)
        else:
            if _sub in _ALWAYS_EREC:
                erec.append(_i)
            elif _sub == "SUPPORTS":
                (erec if _is_erec_item(_i) else fab).append(_i)
            else:
                fab.append(_i)
    def wg(items,label,bg):
        nonlocal row
        if not items: return
        ws.merge_cells(f"A{row}:{last}{row}")
        c=ws.cell(row=row,column=1,value=label)
        st(c,bold=True,sz=10,fc=C_HDR_FG,bg=bg,h="center"); ws.row_dimensions[row].height=16; row+=1
        ss="FABRICATION" if "FABRICATION" in label else "ERECTION"
        alt=False; cur=None; no=1
        for item in sorted(items,key=lambda i:_SUBSEC_IDX.get(i["subsec"],99)):
            if item["subsec"]!=cur:
                ws.merge_cells(f"A{row}:{last}{row}")
                c=ws.cell(row=row,column=1,value=item["subsec"])
                st(c,bold=True,sz=9,fc=C_HDR_FG,bg=C_SUB_BG,h="left",indent=1)
                ws.row_dimensions[row].height=14; row+=1; cur=item["subsec"]; alt=False
            bg2=C_ALT_BG if alt else None
            ic=item.get("item_code","")
            desc=item["desc"]
            desc_lines=max(1,-(-len(desc)//75))  # ceil(len/75) theo do rong cot B=75
            ws.row_dimensions[row].height=max(14,desc_lines*14)
            v=[str(no),desc,item["size"],item.get("qty_str",item["qty"]),item["unit"],ss]
            a=["center","left","center","center","center","center"]
            if has_item: v.append(ic); a.append("left")
            for j,(vv,aa) in enumerate(zip(v,a),1):
                wrap=(j==2)  # wrap=True cho cot COMPONENT DESCRIPTION
                c=ws.cell(row=row,column=j,value=vv); st(c,sz=9,bg=bg2,h=aa,wrap=wrap)
            row+=1; no+=1; alt=not alt
    wg(fab,"FABRICATION MATERIALS",C_FAB_BG)
    wg(erec,"ERECTION MATERIALS",C_EREC_BG)
    ws.row_dimensions[row].height=6; row+=1
    ws.merge_cells(f"A{row}:{last}{row}")
    names=", ".join(os.path.splitext(os.path.basename(f))[0] for f in source_files)
    foot=f"Source: {names} | Auto-generated by mto_from_dwg.py"
    c=ws.cell(row=row,column=1,value=foot)
    c.font=Font(name="Arial",size=8,italic=True,color=C_FOOT_FG)
    c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
    ws.row_dimensions[row].height=max(14,min(-(-len(foot)//90)*12,50))
    ws.freeze_panes="A4"
    try:
        wb.save(out_path)
    except PermissionError:
        alt=out_path.replace(".xlsx",f"_{int(time.time())}.xlsx")
        print(f"  [CANH BAO] File dang mo! Luu vao: {os.path.basename(alt)}")
        wb.save(alt)

def write_xlsx_merged(merged_items, out_path, source_names):
    has_item=any(m.get("item_code","") for m in merged_items)
    wb=openpyxl.Workbook()
    ws,last,_=_make_ws(wb,has_item,True)
    if has_item:
        hdrs=["NO.","COMPONENT DESCRIPTION","NOM. SIZE (MM/INCH)","QTY","UNIT","SECTION","ITEM CODE","LINE NUMBERS"]
        alns=["center","center","center","center","center","center","left","left"]
    else:
        hdrs=["NO.","COMPONENT DESCRIPTION","NOM. SIZE (MM/INCH)","QTY","UNIT","SECTION","LINE NUMBERS"]
        alns=["center","center","center","center","center","center","left"]
    row=1
    ws.merge_cells(f"A{row}:{last}{row}")
    c=ws.cell(row=row,column=1,value="MATERIAL TAKE-OFF - TONG HOP")
    st(c,bold=True,sz=13,fc=C_TITLE,h="center"); ws.row_dimensions[row].height=24; row+=1
    names=", ".join(source_names)
    src=f"Tong hop tu {len(source_names)} ban ve: {names}"
    ws.merge_cells(f"A{row}:{last}{row}")
    c=ws.cell(row=row,column=1,value=src)
    st(c,sz=9,bg=C_LINE_BG,h="left",wrap=True)
    ws.row_dimensions[row].height=max(16,min(-(-len(src)//100)*14,80)); row+=1
    for j,(h,a) in enumerate(zip(hdrs,alns),1):
        c=ws.cell(row=row,column=j,value=h)
        st(c,bold=True,sz=10,fc=C_HDR_FG,bg=C_HDR_BG,h=a,wrap=True)
    ws.row_dimensions[row].height=30; row+=1
    _ALWAYS_EREC={"GASKETS","BOLTS","SPECIALTY ITEMS","INSTRUMENTS","VALVES / IN-LINE ITEMS"}
    fab=[]; erec=[]
    for _i in merged_items:
        _sub=_i.get("subsec",""); _du=_i.get("desc","").upper()
        # FLANGES: WN/SO/SW -> luon FAB; BLIND -> luon EREC (ap truoc section)
        if _sub == "FLANGES":
            (erec if "BLIND" in _du else fab).append(_i); continue
        _sec=_i.get("section","").upper()
        if "ERECTION" in _sec:
            erec.append(_i)
        elif "NEW MATERIALS" in _sec:
            (erec if _is_erec_item(_i) else fab).append(_i)
        else:
            if _sub in _ALWAYS_EREC:
                erec.append(_i)
            elif _sub == "SUPPORTS":
                (erec if _is_erec_item(_i) else fab).append(_i)
            else:
                fab.append(_i)
    def wg(items,label,bg):
        nonlocal row
        if not items: return
        ws.merge_cells(f"A{row}:{last}{row}")
        c=ws.cell(row=row,column=1,value=label)
        st(c,bold=True,sz=10,fc=C_HDR_FG,bg=bg,h="center"); ws.row_dimensions[row].height=16; row+=1
        ss="FABRICATION" if "FABRICATION" in label else "ERECTION"
        alt=False; cur=None; no=1
        for item in sorted(items,key=lambda i:_SUBSEC_IDX.get(i["subsec"],99)):
            if item["subsec"]!=cur:
                ws.merge_cells(f"A{row}:{last}{row}")
                c=ws.cell(row=row,column=1,value=item["subsec"])
                st(c,bold=True,sz=9,fc=C_HDR_FG,bg=C_SUB_BG,h="left",indent=1)
                ws.row_dimensions[row].height=14; row+=1; cur=item["subsec"]; alt=False
            bg2=C_ALT_BG if alt else None
            ic=item.get("item_code","")
            desc=item["desc"]
            desc_lines=max(1,-(-len(desc)//75))  # ceil(len/75) theo do rong cot B=75
            ls,_=_fmt_linenos(item["lines"])
            ln_lines=_vis_lines(ls,col_w=38)  # tinh ca wrap theo col width=40
            ws.row_dimensions[row].height=max(desc_lines,ln_lines)*14
            v=[str(no),desc,item["size"],item["qty_str"],item["unit"],ss]
            a=["center","left","center","center","center","center"]
            if has_item: v.append(ic); a.append("left")
            v.append(ls); a.append("left")
            lineno_col=len(v)
            for j,(vv,aa) in enumerate(zip(v,a),1):
                # wrap=True cho cot DESC (j==2) va cot LINE NUMBERS (j==lineno_col)
                wrap=(j==2) or (j==lineno_col)
                c=ws.cell(row=row,column=j,value=vv); st(c,sz=9,bg=bg2,h=aa,wrap=wrap)
            row+=1; no+=1; alt=not alt
    wg(fab,"FABRICATION MATERIALS",C_FAB_BG)
    wg(erec,"ERECTION MATERIALS",C_EREC_BG)
    ws.row_dimensions[row].height=6; row+=1
    ws.merge_cells(f"A{row}:{last}{row}")
    foot=f"Source: {names} | Auto-generated by mto_from_dwg.py"
    c=ws.cell(row=row,column=1,value=foot)
    c.font=Font(name="Arial",size=8,italic=True,color=C_FOOT_FG)
    c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
    ws.row_dimensions[row].height=max(14,min(-(-len(foot)//100)*12,50))
    ws.freeze_panes="A4"
    try:
        wb.save(out_path)
    except PermissionError:
        alt=out_path.replace(".xlsx",f"_{int(time.time())}.xlsx")
        print(f"  [CANH BAO] File dang mo! Luu vao: {os.path.basename(alt)}")
        wb.save(alt)

# --- GOP DU LIEU ---
def parse_qty(s):
    """Chuyen chuoi qty thanh float.
    - Xu ly dau phay phan cach hang nghin: '1,500' -> 1500.0
    - Dung regex an toan hon (khong match '.' don le)
    - Tra ve 0.0 neu khong phan tich duoc"""
    raw=str(s).replace(",","").strip()
    m=re.search(r'\d+\.?\d*|\.\d+',raw)
    if not m: return 0.0
    try: return float(m.group())
    except ValueError: return 0.0

def fmt_qty(val,unit):
    # QTY chi la so, chu M/SET hien thi o cot UNIT
    if val == int(val):
        return str(int(val))
    return f"{val:.3f}".rstrip('0').rstrip('.')

def _desc_merge_key(desc):
    """Chuan hoa mo ta de dung lam key gop.
    FIX 2025: chuan hoa typo phon bien giua cac ban ve:
    - 'S-20, 150 LBS' va 'S-20 150 LBS' (thieu/them dau phay)
    - 'B7 / A194' va 'B7/ A194' va 'B7 /A194' (whitespace quanh /)
    - Multi-space, multi-comma, trailing dash placeholder ('-')
    - 'ID NO.:XXX' (tham chieu noi bo)
    Strategy: bo TAT CA separator (whitespace, comma, dash, slash, colon, dot)
    -> chi con [A-Z0-9\"'] -> merge key cuoi cung khong nhay cam voi typo separator.
    """
    import re
    d = desc.upper()
    # 1. Bo 'ID NO.:XXX' tham chieu noi bo (tag dinh danh, khong phan biet vat lieu)
    d = re.sub(r',?\s*\bID\s*NO\.?:?\s*\S+', '', d, flags=re.I)
    # 2. Bo het separator: whitespace, ',-./:'
    # Giu lai chi alphanumeric + ' va " (vi 1/2" la size co y nghia)
    d = re.sub(r'[\s,\-/:.]+', '', d)
    return d.strip()

def merge_items(all_items):
    """Gop cac items trung nhau tu nhieu ban ve thanh 1 dong tong hop.
    Key gop: (_desc_merge_key(desc), size, unit, subsec).
    - Dung subsec thay vi section: GASKET tu Sheet1 (section=ERECTION) va
      Sheet2 (section=FABRICATION) van duoc gop vao 1 dong.
    - Dung _desc_merge_key thay vi desc goc: cung loai vat lieu nhung ngat
      dong o vi tri khac ('/ ') van duoc gop. VD: BALL VALVE voi 3 dong lien
      tuc co the bi ngat khac nhau giua cac ban ve."""
    merged=OrderedDict()
    for item in all_items:
        key=(_desc_merge_key(item["desc"]),item["size"],item["unit"],item["subsec"])
        if key not in merged:
            merged[key]={"desc":item["desc"],"size":item["size"],"unit":item["unit"],
                         "section":item["section"],"subsec":item["subsec"],"qty":0.0,
                         "lines":[],"pt":item["pt"],"item_code":item.get("item_code","")}
        merged[key]["qty"]+=parse_qty(item["qty"])
        if item["line"] not in merged[key]["lines"]: merged[key]["lines"].append(item["line"])
    result=list(merged.values())
    for m in result: m["qty_str"]=fmt_qty(m["qty"],m["unit"])
    return result

def _extract_one_dwg(args):
    """Worker for ProcessPoolExecutor: parse one DXF with its original DWG name."""
    dxf_file, dwg_name = args
    try:
        return (dxf_file, extract_mto(dxf_file, orig_name=dwg_name))
    except Exception:
        return (dxf_file, None)

# ============================================================
# FIX 2025: Item-level cache - skip extract on 2nd run if DWG unchanged
# ============================================================
def _items_cache_path(dwg_path):
    """Pickle path luu items extract tu DWG nay."""
    cache_dir = os.path.join(os.path.dirname(os.path.abspath(dwg_path)), '_mto_items_cache')
    try: os.makedirs(cache_dir, exist_ok=True)
    except Exception: return None
    name = os.path.splitext(os.path.basename(dwg_path))[0]
    return os.path.join(cache_dir, name + '.pkl')

def _items_cache_load(dwg_path):
    """Load items cached neu DWG khong doi (so mtime + size)."""
    pkl = _items_cache_path(dwg_path)
    if not pkl or not os.path.exists(pkl):
        return None
    try:
        with open(pkl, 'rb') as f:
            blob = pickle.load(f)
        if blob.get('version') != _ITEM_CACHE_VERSION:
            return None
        st = os.stat(dwg_path)
        if blob.get('mtime') != st.st_mtime or blob.get('size') != st.st_size:
            return None
        return blob.get('items')
    except Exception:
        return None

def _items_cache_save(dwg_path, items):
    """Pickle items + mtime/size cua DWG."""
    pkl = _items_cache_path(dwg_path)
    if not pkl:
        return
    try:
        st = os.stat(dwg_path)
        with open(pkl, 'wb') as f:
            pickle.dump({
                'version': _ITEM_CACHE_VERSION,
                'mtime': st.st_mtime,
                'size': st.st_size,
                'items': items,
            }, f)
    except Exception:
        pass

# ============================================================
# FIX 2025: Hybrid LISP-first + Self-validation + Auto-diff
# ============================================================
# Mode E: dung LISP _MTO.xlsx (authoritative) khi co, fallback Python parser.
# Validate moi item theo 5 rule. So sanh Python vs LISP khi ca 2 cung co.

_PY_FOOTER_MARKER = "Auto-generated by mto_from_dwg.py"

def _lisp_mto_xlsx_path(dwg_path):
    """Tra ve path file LISP MTO xlsx canh DWG (neu co va KHONG phai do Python tao)."""
    if not dwg_path:
        return None
    base = os.path.splitext(dwg_path)[0]
    cand = base + "_MTO.xlsx"
    if not os.path.exists(cand):
        return None
    # Phan biet LISP vs Python: doc footer cuoi sheet dau, neu co marker Python -> bo
    try:
        wb = openpyxl.load_workbook(cand, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        # Footer thuong o cuoi (max 30 row cuoi)
        for r in range(max(1, ws.max_row - 30), ws.max_row + 1):
            for c in range(1, min(ws.max_column, 4) + 1):
                v = ws.cell(r, c).value
                if v and _PY_FOOTER_MARKER in str(v):
                    wb.close()
                    return None  # day la file do Python tao -> khong dung lam ground-truth
        wb.close()
    except Exception:
        return None
    return cand

def _load_lisp_items(xlsx_path, dwg_name):
    """Doc items tu LISP _MTO.xlsx. Format LISP: 7 cot
    [PT NO | DESCRIPTION | SIZE | QTY | UNIT | SECTION | ITEM CODE].
    Subsec marker la cell duy nhat tren 1 row (PIPE/FITTINGS/FLANGES/...).
    Section marker tuong tu (FABRICATION MATERIALS / ERECTION MATERIALS / NEW MATERIALS).
    Tra ve list dict tuong duong format Python: 
      {desc, size, qty, unit, section, subsec, line, source, pt, item_code}.
    """
    SUBSEC_MARKERS = {'PIPE', 'FITTINGS', 'FLANGES', 'GASKETS', 'BOLTS',
                      'VALVES / IN-LINE ITEMS', 'VALVES', 'SPECIALTY ITEMS',
                      'INSTRUMENTS', 'SUPPORTS', 'OTHERS'}
    SECTION_MARKERS = {'FABRICATION MATERIALS', 'ERECTION MATERIALS', 'NEW MATERIALS'}
    items = []
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    except Exception as e:
        return []
    line_no = ''
    for ws in wb.worksheets:
        cur_subsec = None
        cur_section = ''
        # Tim line number tu vai row dau (LINE NUMBER(S):)
        for r in range(1, min(ws.max_row, 6) + 1):
            for c in range(1, min(ws.max_column, 3) + 1):
                v = str(ws.cell(r, c).value or '').strip()
                if 'LINE NUMBER' in v.upper() and ':' in v:
                    # vd 'LINE NUMBER(S):\n6"-FW-110403...'
                    parts = v.split(':', 1)
                    if len(parts) > 1:
                        line_no = re.sub(r'\s+', ' ', parts[1].strip()).strip()
        for r in range(1, ws.max_row + 1):
            row = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            non_empty = [(c+1, v) for c, v in enumerate(row) if v not in (None, '', ' ')]
            if not non_empty:
                continue
            # Subsec / Section marker = chi 1 cell co value
            if len(non_empty) == 1:
                val = str(non_empty[0][1]).strip().upper()
                if val in SUBSEC_MARKERS:
                    cur_subsec = val
                    continue
                if val in SECTION_MARKERS:
                    cur_section = val.replace(' MATERIALS', '')
                    continue
            # Item row: PT NO o cot 1, DESC o cot 2
            pt = str(row[0] or '').strip() if len(row) > 0 else ''
            if not re.match(r'^\d+$', pt):
                continue
            desc = str(row[1] or '').strip() if len(row) > 1 else ''
            if not desc or len(desc) < 5 or ',' not in desc:
                continue
            size = str(row[2] or '').strip() if len(row) > 2 else ''
            qty_v = row[3] if len(row) > 3 else None
            unit = str(row[4] or '').strip() if len(row) > 4 else ''
            section = str(row[5] or '').strip().upper() if len(row) > 5 else cur_section
            item_code = str(row[6] or '').strip() if len(row) > 6 else ''
            qty = '' if qty_v is None else str(qty_v).strip()
            items.append({
                'desc': desc, 'size': size, 'qty': qty, 'unit': unit,
                'section': section or cur_section, 'subsec': cur_subsec or 'OTHERS',
                'line': line_no, 'source': dwg_name + '.dwg',
                'pt': pt, 'item_code': item_code,
            })
    try: wb.close()
    except: pass
    return items


# ---- Self-validation rules ----
def _validate_item(item):
    """Tra ve list cac warning strings cho 1 item. Empty = OK."""
    warns = []
    desc = (item.get('desc') or '').strip()
    size = (item.get('size') or '').strip()
    qty_raw = item.get('qty', '')
    subsec = (item.get('subsec') or '').upper()
    du = desc.upper()
    # Rule 1: qty > 0
    try:
        q = parse_qty(qty_raw) if qty_raw not in (None, '') else 0
        if q <= 0:
            warns.append(f'qty<=0 ({qty_raw!r})')
    except Exception:
        warns.append(f'qty parse fail ({qty_raw!r})')
    # Rule 2: size required for non-bolt/non-gasket/non-support-misc
    needs_size = not any(k in du for k in ['BOLT', 'GASKET', 'GKT', 'STRAINER',
                                            'INSTRUMENT', 'NUT', 'WASHER'])
    if needs_size and not size:
        # Skip support sub-items co ten don gian
        if not (subsec == 'SUPPORTS' and (
                'STRUCTURE' in du or 'BRACKET' in du or 'PAD' in du)):
            warns.append('size missing')
    # Rule 3: spec marker (ASTM/ASME/MSS/API/EN/ISO/DIN) - moi BOM item phai co
    if not re.search(r'\b(ASTM|ASME|MSS|ANSI|API|EN\s*\d|ISO\s*\d|DIN|A105|A106|A234|A193|A194)\b', du):
        # Ngoai le: CAC item structural don gian (chi name, khong spec)
        if not (subsec == 'SUPPORTS' and len(desc) < 60):
            warns.append('no spec marker (ASTM/ASME/MSS/API/EN)')
    # Rule 4: subsec consistent voi classifier
    try:
        expected = subsec_from_desc(desc)
        if expected and expected != subsec:
            warns.append(f'subsec mismatch (file={subsec}, classifier={expected})')
    except Exception:
        pass
    # Rule 5: khong concat 2 ASTM/2 ASME-spec (heuristic concat bug)
    if du.count('ASTM A') > 1 and 'GALVANIZED AS PER' not in du:
        warns.append('multiple ASTM specs (concat bug?)')
    if du.count('ASME B16') > 2:
        warns.append('multiple ASME B16 specs (concat bug?)')
    return warns


# ---- Auto-diff Python vs LISP ----
def _norm_for_diff(d):
    if d is None: return ''
    return re.sub(r'[\s,\-/:.]+', '', str(d).upper())

def _diff_items(lisp_items, py_items):
    """So sanh items LISP vs items Python (cung 1 drawing). Tra ve list diff dict."""
    def index(items):
        idx = {}
        for it in items:
            k = (_norm_for_diff(it.get('desc'))[:80], _norm_for_diff(it.get('size')))
            idx.setdefault(k, []).append(it)
        return idx
    lisp_idx = index(lisp_items)
    py_idx = index(py_items)
    diffs = []
    all_keys = set(lisp_idx) | set(py_idx)
    for k in sorted(all_keys):
        ls = lisp_idx.get(k, [])
        ps = py_idx.get(k, [])
        if ls and not ps:
            for it in ls:
                diffs.append({'kind': 'missing_in_py', 'lisp': it, 'py': None,
                              'desc': it['desc'], 'size': it['size'], 'qty': it['qty']})
        elif ps and not ls:
            for it in ps:
                diffs.append({'kind': 'phantom_in_py', 'lisp': None, 'py': it,
                              'desc': it['desc'], 'size': it['size'], 'qty': it['qty']})
        else:
            # Compare qty (sum)
            lq = sum(parse_qty(x.get('qty', 0) or 0) for x in ls)
            pq = sum(parse_qty(x.get('qty', 0) or 0) for x in ps)
            if abs(lq - pq) > 0.01:
                diffs.append({'kind': 'qty_mismatch', 'lisp': ls[0], 'py': ps[0],
                              'desc': ls[0]['desc'], 'size': ls[0]['size'],
                              'qty': f'lisp={lq}, py={pq}'})
    return diffs


# ---- Audit sheet writer ----
def _write_audit_sheets(out_path, hybrid_stats, warnings, diffs):
    """Mo file MTO_TONG_HOP da co va add 3 sheet: AUDIT_HYBRID, AUDIT_WARN, AUDIT_DIFF."""
    if not os.path.exists(out_path):
        return
    try:
        wb = openpyxl.load_workbook(out_path)
    except Exception:
        return
    # Remove old audit sheets neu co
    for name in ['AUDIT_HYBRID', 'AUDIT_WARN', 'AUDIT_DIFF']:
        if name in wb.sheetnames:
            wb.remove(wb[name])
    # AUDIT_HYBRID
    ws = wb.create_sheet('AUDIT_HYBRID')
    ws.append(['DRAWING', 'SOURCE', 'NUM_ITEMS', 'NOTE'])
    ws.cell(1, 1).font = Font(bold=True)
    ws.cell(1, 2).font = Font(bold=True)
    ws.cell(1, 3).font = Font(bold=True)
    ws.cell(1, 4).font = Font(bold=True)
    for d in hybrid_stats:
        ws.append([d['drawing'], d['source'], d['num_items'], d.get('note', '')])
    for col, w in zip('ABCD', [40, 18, 12, 50]):
        ws.column_dimensions[col].width = w
    # AUDIT_WARN
    ws = wb.create_sheet('AUDIT_WARN')
    ws.append(['DRAWING', 'DESC', 'SIZE', 'QTY', 'SUBSEC', 'WARNINGS'])
    for c in range(1, 7):
        ws.cell(1, c).font = Font(bold=True)
    for w in warnings:
        ws.append([w['drawing'], w['desc'][:120], w['size'], w['qty'],
                   w['subsec'], '; '.join(w['warns'])])
    for col, w_ in zip('ABCDEF', [30, 80, 12, 8, 22, 60]):
        ws.column_dimensions[col].width = w_
    # AUDIT_DIFF
    ws = wb.create_sheet('AUDIT_DIFF')
    ws.append(['DRAWING', 'KIND', 'DESC', 'SIZE', 'QTY_INFO'])
    for c in range(1, 6):
        ws.cell(1, c).font = Font(bold=True)
    for d in diffs:
        ws.append([d['drawing'], d['kind'], d['desc'][:120],
                   d.get('size', ''), str(d.get('qty', ''))])
    for col, w_ in zip('ABCDE', [30, 18, 80, 12, 30]):
        ws.column_dimensions[col].width = w_
    try:
        wb.save(out_path)
    except PermissionError:
        alt = out_path.replace('.xlsx', f'_{int(time.time())}.xlsx')
        wb.save(alt)


def main(files, no_audit=False, no_cache=False, no_hybrid=False, no_validate=False):
    """FIX 2025 (Mode E):
    - no_hybrid=True: bo qua check LISP _MTO.xlsx, luon dung Python parser
    - no_validate=True: bo qua audit (validate + diff)
    Default: dung LISP neu co (chinh xac hon), Python fallback. Audit luon chay.
    """
    print(f"\n{'='*60}\n  MTO FROM DWG v1.1 - {len(files)} file (Hybrid + Audit)\n{'='*60}")
    _t_start = time.time()

    # FIX 2025: Item-level cache - check truoc khi convert/extract
    # Neu DWG khong doi (mtime/size khop), load items tu pickle, skip ca convert
    if no_audit is False and os.environ.get('MTO_NO_AUDIT', '').lower() in ('1','true','yes'):
        no_audit = True
    if no_cache is False and os.environ.get('MTO_NO_CACHE', '').lower() in ('1','true','yes'):
        no_cache = True
    if no_hybrid is False and os.environ.get('MTO_NO_HYBRID', '').lower() in ('1','true','yes'):
        no_hybrid = True
    if no_validate is False and os.environ.get('MTO_NO_VALIDATE', '').lower() in ('1','true','yes'):
        no_validate = True

    # FIX 2025 Mode D: Hybrid LISP-first
    # Voi moi DWG, neu co LISP _MTO.xlsx canh do -> dung lam authoritative.
    # Stats cho AUDIT_HYBRID sheet.
    lisp_items_per_file = {}     # dwg_path -> items (tu LISP)
    py_items_per_file = {}       # dwg_path -> items (tu Python, neu can chay diff)
    hybrid_stats = []
    if not no_hybrid:
        for f in files:
            lp = _lisp_mto_xlsx_path(f)
            if lp:
                base = os.path.splitext(os.path.basename(f))[0]
                items = _load_lisp_items(lp, base)
                if items:
                    lisp_items_per_file[f] = items
        if lisp_items_per_file:
            print(f"  Hybrid: {len(lisp_items_per_file)}/{len(files)} file co LISP _MTO.xlsx (dung lam ground-truth)")

    cached_items_per_file = {}
    files_to_process = []
    # Luon load Python cache cho TAT CA file (re~free) -> de diff vs LISP
    # MTO_FORCE_DIFF=1 -> chay Python cho TAT CA file ngay ca khi co LISP (de diff)
    _force_diff = os.environ.get('MTO_FORCE_DIFF', '').lower() in ('1','true','yes')
    if _force_diff:
        print("  [MTO_FORCE_DIFF=1] Se chay Python parser cho TAT CA file de diff voi LISP")
    if not no_cache:
        for f in files:
            cached = _items_cache_load(f)
            if cached is not None:
                cached_items_per_file[f] = cached
        n_hits = len(cached_items_per_file)
        if n_hits:
            print(f"  Item cache hit: {n_hits}/{len(files)} file")
    # Xac dinh file CAN extract = co LISP -> bo qua (tru khi force_diff);
    # khong co LISP va khong co cache -> phai chay Python.
    for f in files:
        if f in lisp_items_per_file and not _force_diff:
            continue  # LISP la authoritative, khong can chay Python
        if f not in cached_items_per_file:
            files_to_process.append(f)

    _dt_conv = 0.0
    _dt_extract = 0.0
    fresh_items_per_file = {}  # f (dwg path) -> items list

    if files_to_process:
        _t_conv = time.time()
        dxf_files, tmp_dir = dwg_to_dxf(files_to_process, no_audit=no_audit)
        _dt_conv = time.time() - _t_conv

        if not dxf_files:
            print("\n[LOI] Khong the chuyen DWG sang DXF!")
            if cached_items_per_file:
                print("  (Van dung items cache cho cac file truoc do)")
                dxf_files = []
                tmp_dir = None
            else:
                return None

        if dxf_files:
            print(f"\n  Da chuyen: {len(dxf_files)} file DXF  (conversion: {_dt_conv:.1f}s)")
        _t_extract = time.time()

        # Map DXF -> DWG goc (file_to_process)
        dxf_to_dwg_path = {}
        for i, dxf in enumerate(dxf_files):
            if i < len(files_to_process):
                dxf_to_dwg_path[dxf] = files_to_process[i]
            else:
                dxf_to_dwg_path[dxf] = None

        if len(dxf_files) > 1:
            try:
                from concurrent.futures import ProcessPoolExecutor
                import multiprocessing
                args_list = [
                    (dxf, os.path.splitext(os.path.basename(dxf_to_dwg_path.get(dxf) or dxf))[0])
                    for dxf in dxf_files
                ]
                n = min(len(dxf_files), multiprocessing.cpu_count())
                with ProcessPoolExecutor(max_workers=n) as ex:
                    results = list(ex.map(_extract_one_dwg, args_list))
                for dxf_file, items in results:
                    dwg_path = dxf_to_dwg_path.get(dxf_file)
                    if items:
                        fresh_items_per_file[dwg_path] = items
                        print(f"    -> {len(items)} muc  ({os.path.basename(dxf_file)})")
                    else:
                        print(f"    -> SKIP          ({os.path.basename(dxf_file)})")
            except Exception as e:
                print(f"  [WARN] Parallel parse failed ({e}), falling back to serial")
                for dxf_file in dxf_files:
                    dwg_path = dxf_to_dwg_path.get(dxf_file)
                    dwg_name = os.path.splitext(os.path.basename(dwg_path or dxf_file))[0]
                    items = extract_mto(dxf_file, orig_name=dwg_name)
                    if items:
                        fresh_items_per_file[dwg_path] = items
                        print(f"    -> {len(items)} muc")
                    else:
                        print(f"    -> SKIP")
        elif dxf_files:
            for dxf_file in dxf_files:
                dwg_path = dxf_to_dwg_path.get(dxf_file)
                dwg_name = os.path.splitext(os.path.basename(dwg_path or dxf_file))[0]
                items = extract_mto(dxf_file, orig_name=dwg_name)
                if items:
                    fresh_items_per_file[dwg_path] = items
                    print(f"    -> {len(items)} muc")
                else:
                    print(f"    -> SKIP")

        _dt_extract = time.time() - _t_extract

        # FIX 2025: Pickle items cho lan sau
        if not no_cache:
            for dwg_path, items in fresh_items_per_file.items():
                if dwg_path:
                    _items_cache_save(dwg_path, items)
    else:
        tmp_dir = None
        dxf_files = []

    # Gop items: LISP (uu tien) + cached Python + fresh Python
    all_items = []
    ok_files = []
    for f in files:
        # Priority: LISP > cached Python > fresh Python
        items = (lisp_items_per_file.get(f)
                 or cached_items_per_file.get(f)
                 or fresh_items_per_file.get(f))
        if items:
            all_items.extend(items)
            ok_files.append(f)
            base = os.path.splitext(os.path.basename(f))[0]
            if f in lisp_items_per_file:
                src = 'LISP (authoritative)'
            elif f in cached_items_per_file:
                src = 'Python (cached)'
            else:
                src = 'Python (extracted)'
            hybrid_stats.append({'drawing': base, 'source': src,
                                 'num_items': len(items), 'note': ''})

    print(f"\n  Extract: {_dt_extract:.1f}s ({len(all_items)} items, "
          f"{len(lisp_items_per_file)} LISP + {len(cached_items_per_file)} cache hit + "
          f"{len(fresh_items_per_file)} fresh)")

    if not all_items:
        print("\n[LOI] Khong co du lieu!"); 
        return None
    
    _t_write = time.time()
    out_dir = os.path.dirname(os.path.abspath(files[0]))
    print(f'\n  Thu muc xuat: {out_dir}')
    out_paths = []
    
    # FIX 2025 Mode D: KHONG ghi de file LISP _MTO.xlsx
    # File LISP la authoritative -> Python output dung suffix khac (_MTO_PY.xlsx)
    # neu drawing co LISP. Khong co LISP -> ghi binh thuong _MTO.xlsx.
    def _per_file_out_name(base, dwg_path):
        if dwg_path in lisp_items_per_file:
            return base + "_MTO_PY.xlsx"  # khong de len LISP
        return base + "_MTO.xlsx"

    if len(ok_files) == 1:
        f0 = ok_files[0]
        base = os.path.splitext(os.path.basename(f0))[0]
        op = os.path.join(out_dir, _per_file_out_name(base, f0))
        write_xlsx(all_items, op, files)
        out_paths.append(op)
        print(f"\n  Xuat: {os.path.basename(op)}")
    else:
        # Mapping: dwg name (file basename) -> items (cached + fresh, indexed by dwg path)
        for orig_file in ok_files:
            base = os.path.splitext(os.path.basename(orig_file))[0]
            items = [i for i in all_items if os.path.splitext(i["source"])[0] == base]
            if items:
                op = os.path.join(out_dir, _per_file_out_name(base, orig_file))
                write_xlsx(items, op, [orig_file])
                out_paths.append(op)
                print(f"\n  Xuat: {os.path.basename(op)}")
        
        merged = merge_items(all_items)
        dup = sum(1 for m in merged if len(m["lines"]) > 1)
        print(f"\n  Gop: {len(all_items)} -> {len(merged)} loai ({dup} cong don)")
        op = os.path.join(out_dir, "MTO_TONG_HOP.xlsx")
        
        # ✅ Xóa file cũ nếu tồn tại
        if os.path.exists(op):
            try:
                os.remove(op)
                print(f"  Da xoa file cu")
            except PermissionError:
                print(f"  ⚠ File dang mo, tao ten moi")
                op = os.path.join(out_dir, f"MTO_TONG_HOP_{int(time.time())}.xlsx")
            except Exception as e:
                print(f"  ⚠ {e}")
        
        write_xlsx_merged(merged, op, [os.path.basename(f) for f in files])
        out_paths.append(op)
        print(f"\n  Xuat: {os.path.basename(op)}")

        # FIX 2025 Mode B: Audit (validate + diff) -> them vao MTO_TONG_HOP
        if not no_validate:
            warnings_list = []
            diff_list = []
            for it in all_items:
                ws_ = _validate_item(it)
                if ws_:
                    src_base = os.path.splitext(it.get('source', '?'))[0]
                    warnings_list.append({
                        'drawing': src_base,
                        'desc': it.get('desc', ''),
                        'size': it.get('size', ''),
                        'qty': it.get('qty', ''),
                        'subsec': it.get('subsec', ''),
                        'warns': ws_,
                    })
            # Diff: drawing nao co CA LISP va Python (cached or fresh) -> so sanh
            force_diff = os.environ.get('MTO_FORCE_DIFF', '').lower() in ('1','true','yes')
            for f in files:
                lisp_it = lisp_items_per_file.get(f)
                py_it = cached_items_per_file.get(f) or fresh_items_per_file.get(f)
                if lisp_it and py_it:
                    base = os.path.splitext(os.path.basename(f))[0]
                    for d in _diff_items(lisp_it, py_it):
                        d['drawing'] = base
                        diff_list.append(d)
            _write_audit_sheets(op, hybrid_stats, warnings_list, diff_list)
            n_warn = len(warnings_list)
            n_diff = len(diff_list)
            print(f"\n  AUDIT: {n_warn} warning, {n_diff} diff Python<->LISP "
                  f"(xem sheet AUDIT_HYBRID/AUDIT_WARN/AUDIT_DIFF)")

    _dt_write = time.time() - _t_write
    _dt_total = time.time() - _t_start
    print(f"\n{'='*60}\n  XONG! {len(files)} file -> {len(out_paths)} Excel")
    for p in out_paths: 
        print(f"    {p}")
    print(f"\n  TIMING: Convert={_dt_conv:.1f}s | Extract={_dt_extract:.1f}s | "
          f"Write={_dt_write:.1f}s | TOTAL={_dt_total:.1f}s  "
          f"({_dt_total/max(1,len(files)):.1f}s/file)")
    print(f"{'='*60}\n")
    
    # FIX 2025: KHONG xoa cache dir (_mto_dxf_cache) de lan sau chay nhanh hon
    tmp_dir = locals().get('tmp_dir')
    if tmp_dir and os.path.exists(tmp_dir) and '_mto_dxf_cache' not in tmp_dir:
        try:
            shutil.rmtree(tmp_dir, ignore_errors=True)
        except:
            pass
    elif tmp_dir and '_mto_dxf_cache' in tmp_dir:
        print(f"  (Giu DXF cache tai: {tmp_dir} - lan sau chay nhanh hon)")
    
    # Tu dong mo file tong hop sau khi xong
    if out_paths:
        file_to_open = next(
            (p for p in out_paths if 'TONG_HOP' in os.path.basename(p)),
            out_paths[-1]
        )
        file_to_open = os.path.normpath(file_to_open)
        print(f'\n  Mo file: {file_to_open}')
        if os.path.exists(file_to_open):
            try:
                import ctypes
                ctypes.windll.shell32.ShellExecuteW(None,'open',file_to_open,None,None,1)
            except:
                try: os.startfile(file_to_open)
                except: subprocess.Popen(['explorer.exe', file_to_open])
        else:
            print(f'  Khong tim thay: {file_to_open}')

    return out_paths


if __name__=="__main__":
    if len(sys.argv)>1:
        files=sys.argv[1:]
    else:
        import tkinter as tk
        from tkinter import filedialog
        root=tk.Tk(); root.withdraw()
        files=list(filedialog.askopenfilenames(
            title="Chon file DWG",filetypes=[("DWG","*.dwg"),("All","*.*")]))
        if not files: sys.exit(0)

    main(files)
