#!/usr/bin/env python3
"""mto_from_dxf.py v4.3 (2026-04-22) - Xuat MTO tu file DXF"""
# Changelog v4.3 / v1.1 (2026-04-22):
#   - Them extract_bom_table(): ho tro ban ve ISO dang BILL OF MATERIALS (AutoCAD TABLE)
#   - Them _parse_dxf_no_hfilter(): bypass hline-filter cho layer Table
#     (tranh mat rows bi duong ke ngang xoa - FULL COUPLING, REDUCING COUPLING v.v.)
#   - Fix find_mto_layer(): bo fallback sai sang layer nhieu text nhat
#   - Fix find_lineno(): mo rong y<150, loai tru filepath C:\...
#   - Fix detect_cols() fail -> thu BOM fallback thay vi return []
#   - Fix subsec_from_desc(): nhan dang "GKT" la viet tat cua GASKET

import sys, os, re, time, pickle
from collections import OrderedDict, Counter
from functools import lru_cache

# FIX 2025: Item-level cache version (bump khi schema item thay doi)
_ITEM_CACHE_VERSION = 'v3-2025'

def _items_cache_path(dxf_path):
    cache_dir = os.path.join(os.path.dirname(os.path.abspath(dxf_path)), '_mto_items_cache')
    try: os.makedirs(cache_dir, exist_ok=True)
    except Exception: return None
    name = os.path.splitext(os.path.basename(dxf_path))[0]
    return os.path.join(cache_dir, name + '.pkl')

def _items_cache_load(dxf_path):
    pkl = _items_cache_path(dxf_path)
    if not pkl or not os.path.exists(pkl): return None
    try:
        with open(pkl, 'rb') as f: blob = pickle.load(f)
        if blob.get('version') != _ITEM_CACHE_VERSION: return None
        st = os.stat(dxf_path)
        if blob.get('mtime') != st.st_mtime or blob.get('size') != st.st_size: return None
        return blob.get('items')
    except Exception: return None

def _items_cache_save(dxf_path, items):
    pkl = _items_cache_path(dxf_path)
    if not pkl: return
    try:
        st = os.stat(dxf_path)
        with open(pkl, 'wb') as f:
            pickle.dump({'version': _ITEM_CACHE_VERSION, 'mtime': st.st_mtime,
                         'size': st.st_size, 'items': items}, f)
    except Exception: pass
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# --- STYLE CACHE (pre-build objects, reuse across cells) ---
_S  = Side(style="thin", color="00BFBFBF")
_BDR = Border(left=_S, right=_S, top=_S, bottom=_S)

@lru_cache(maxsize=128)
def _font(bold, sz, fc): return Font(name="Arial", bold=bold, size=sz, color=fc or "00000000")
@lru_cache(maxsize=32)
def _fill(bg): return PatternFill("solid", start_color=bg)
@lru_cache(maxsize=32)
def _align(h, wrap, indent): return Alignment(horizontal=h, vertical="center", wrap_text=wrap, indent=indent)

C_HDR_BG="001F4E79"; C_HDR_FG="00FFFFFF"; C_LINE_BG="00D9E1F2"
C_FAB_BG="002E75B6"; C_EREC_BG="0070AD47"; C_SUB_BG="005B9BD5"
C_ALT_BG="00EBF3FB"; C_FOOT_FG="00808080"; C_TITLE="001F4E79"

SUBSEC_ORDER = ["PIPE","FITTINGS","FLANGES","GASKETS","BOLTS",
                "VALVES / IN-LINE ITEMS","SPECIALTY ITEMS","INSTRUMENTS","SUPPORTS","OTHERS"]
_SUBSEC_IDX = {s: i for i, s in enumerate(SUBSEC_ORDER)}  # O(1) sort-key lookup
EREC_SUBSECS = {"GASKETS","BOLTS","VALVES / IN-LINE ITEMS","SPECIALTY ITEMS","INSTRUMENTS","SUPPORTS"}
FAB_SUPPORT_KEYWORDS = [
    "SHOE","DUMMY","TRUNNION","WEAR PAD","WEAR PLATE","LIFTING LUG","LUG",
]

_BRACKET_PAT  = re.compile(r'^<\d+>$')
_QTY_UNIT_RE  = re.compile(r'^([0-9]*\.?[0-9]+)\s*(M|EA|SET|PCS|LM|KG|TON|NOS|LF)$', re.IGNORECASE)
_SHT_RE       = re.compile(r'^(.+?)[\s_]+(?:Sht|Sheet|SHT)[\s_]*(\d+)$', re.IGNORECASE)
_RE_SHT_SUF   = re.compile(r'[\s_-]+(?:SHT|Sht|Sheet)[\s_-]*\d+$', re.IGNORECASE)
_RE_SIZE_PFX  = re.compile(r'^(\d+(?:[-/]\d+)?)(\s*[-_])')

def _dwg_name_to_lineno(name):
    """Chuyen filename DWG/DXF thanh line number sach de attribution chinh xac.
    Vi du:
      '6-FW-110403-S1RW-NI-SHT-01' -> '6"-FW-110403-S1RW-NI'
    Luon dung filename -> tranh bug find_lineno nhat nham cross-reference
    hoac filepath trong title block."""
    if not name:
        return 'UNKNOWN'
    s = os.path.splitext(os.path.basename(name))[0]
    s = _RE_SHT_SUF.sub('', s)
    m = _RE_SIZE_PFX.match(s)
    if m:
        s = f'{m.group(1)}"{m.group(2)}{s[m.end():]}'
    return s

# --- PRE-COMPILED REGEX (parse_dxf hot loop) ---
_RE_MFMT  = re.compile(r'\\[A-Za-z][^;]*;')
_RE_MBRC  = re.compile(r'[{}]')
_RE_MK    = re.compile(r'\\K', re.IGNORECASE)
_RE_MK_SP = re.compile(r'\\K.*?\\k', re.IGNORECASE | re.DOTALL)
_RE_MK_TL = re.compile(r'\\K.*',    re.IGNORECASE)
_RE_NPS   = re.compile(r'\d+["\']|^\d+\/\d+$|\d+\s*[Xx]\s*\d+')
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
_RE_BOLT_KW   = re.compile(r'\bBOLT[S]?\b|\bSTUD[S]?\b|\bNUT[S]?\b|\bWASHER[S]?\b')
# Descriptions whose LEADING word is a bolt-material -> classify as BOLTS even
# when "FLANGE" appears later in the description (e.g. bolts referencing the
# flange they mate with). U-BOLT excluded (pipe support) and handled later.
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

def _norm_subsec(s):
    return re.sub(r'\s*/\s*','/',re.sub(r'\s+',' ',s.upper()).strip())

_SUBSEC_CANON = {_norm_subsec(s): s for s in SUBSEC_ORDER}

def _is_erec_item(i):
    if i["subsec"] not in EREC_SUBSECS: return False
    if i["subsec"]=="SUPPORTS":
        if any(k in i.get("desc","").upper() for k in FAB_SUPPORT_KEYWORDS): return False
    return True

# --- DOC DXF ---
def parse_dxf(filepath):
    raw = None
    for enc in ["utf-8","cp1252","latin-1"]:
        try:
            with open(filepath,"r",encoding=enc,errors="replace") as f: raw=f.read()
            break
        except: pass
    if not raw:
        print(f"  [LOI] Khong doc duoc: {os.path.basename(filepath)}"); return []
    lines = raw.replace('\r\n','\n').replace('\r','\n').split('\n')
    texts=[]; hlines=[]; dlines=[]
    i=0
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
                txt=_RE_MFMT.sub('',txt); txt=_RE_MBRC.sub('',txt).strip()
                if _RE_MK.search(txt):
                    txt=_RE_MK_SP.sub('',txt)
                    txt=_RE_MK_TL.sub('',txt).strip()
                    if len(txt)<3: i+=2; continue
                if txt: texts.append((layer,txt,x,y))
            elif code==0 and etype=="LINE":
                lyr=""; x1=y1=x2=y2=None; j=i+2
                while j<len(lines)-1:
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
                    dx=x2-x1; dy=y2-y1
                    if abs(dy)<1.5 and abs(dx)>5.0:
                        hlines.append((lyr,min(x1,x2),(y1+y2)/2.0,max(x1,x2)))
                    elif abs(dx)>10.0 and abs(dy)>5.0:
                        dlines.append((min(x1,x2),min(y1,y2),max(x1,x2),max(y1,y2)))
        except: pass
        i+=2
    if hlines:
        texts=[t for t in texts if not any(
            abs(ly-t[3])<1.5 and lx1<=t[2]+5<=lx2 for _,lx1,ly,lx2 in hlines)]
    if len(dlines)>=2:
        used=[False]*len(dlines); x_zones=[]
        for a in range(len(dlines)):
            if used[a]: continue
            axmin,aymin,axmax,aymax=dlines[a]; grp=[dlines[a]]
            for b in range(a+1,len(dlines)):
                if used[b]: continue
                bx1,by1,bx2,by2=dlines[b]
                if axmin<bx2 and bx1<axmax and aymin<by2 and by1<aymax:
                    grp.append(dlines[b]); used[b]=True
            if len(grp)>=2:
                x_zones.append((min(d[0] for d in grp),min(d[1] for d in grp),
                                 max(d[2] for d in grp),max(d[3] for d in grp)))
            used[a]=True
        if x_zones:
            def _in_zone(t):
                for zx1,zy1,zx2,zy2 in x_zones:
                    if zx1<=t[2]<=zx2 and zy1<=t[3]<=zy2:
                        h=t[1].strip().rstrip(':').strip()
                        return not _SUBSEC_CANON.get(_norm_subsec(h))
                return False
            texts=[t for t in texts if not _in_zone(t)]
    return texts

# --- DETECT CAU TRUC ---
def find_mto_layer(texts):
    best,best_len=None,9999
    for layer,txt,x,y in texts:
        if "FABRICATION MATERIALS" in txt.upper() and len(layer)<best_len:
            best,best_len=layer,len(layer)
    if best: return best
    for layer,txt,x,y in texts:
        tu=txt.upper()
        if "ERECTION MATERIALS" in tu or "COMPONENT DESCRIPTION" in tu: return layer
    # KHONG fallback theo layer nhieu text nhat — tra ve None de thu BOM fallback
    return None

def detect_cols(mto_texts):
    best_y=None; x_desc=None
    for txt,x,y in mto_texts:
        tu=txt.upper().strip()
        if "COMPONENT DESCRIPTION" in tu or tu in ("DESCRIPTION","COMPONENT DESC","COMP. DESC"):
            if best_y is None or y>best_y: best_y,x_desc=y,x
    if x_desc is None: return None
    hrow=[(txt.upper().strip(),x) for txt,x,y in mto_texts if abs(y-best_y)<8.0]
    x_no=x_size=x_qty=x_item=None
    PT_LABELS  ={"PT","PT NO","NO","NO.","ITEM NO","PT.NO","PT.NO.","PT NO.","PT. NO",
                 "S/N","SN","REF NO","REF.","MARK","MARK NO","ITEM","REF"}
    SIZE_LABELS={"N.S.","N.S","SIZE","NOM SIZE","NOM. SIZE","(INS)","(MM)","NS","NOM.SIZE",
                 "NOMINAL SIZE","BORE","DN","NPS","INCH","MM","DIA.","DIA","NOM. SIZE (MM/INCH)"}
    QTY_LABELS ={"QTY","QUANTITY","QTY.","QTY NO","NUM","NUMBER","TOTAL","TOTAL QTY","PIECES","PCS","QTY/SHEET"}
    for txt,x in hrow:
        if txt in PT_LABELS:
            if x_no is None or x<x_no: x_no=x
        if txt in SIZE_LABELS:
            if x_size is None: x_size=x
        if txt in QTY_LABELS:
            if x_qty is None: x_qty=x
        if any(lbl in txt for lbl in ("ITEM CODE","ITEM CD","CATALOG","MAT CODE","SPIR","TAG NO")):
            if x_item is None: x_item=x
    if x_no is None:
        digit_xs=[x for txt,x,y in mto_texts
                  if txt.strip().isdigit() and int(txt.strip())<200
                  and x<x_desc-3 and y<best_y]
        if digit_xs:
            x_no=float(Counter(round(v) for v in digit_xs).most_common(1)[0][0])
    if x_size is None:
        nps_xs=[x for txt,x,y in mto_texts
                if _RE_NPS.search(txt.strip())
                and x>x_desc+15 and y<best_y]
        if nps_xs:
            x_size=float(Counter(round(v) for v in nps_xs).most_common(1)[0][0])
    if x_no   is None: x_no   =x_desc-max(8.5,abs(x_desc)*0.04)
    if x_size is None: x_size =x_desc+55.0
    if x_qty  is None: x_qty  =x_size+20.0
    return x_no,x_desc,x_size,x_qty,x_item

def detect_sections(mto_texts, all_texts=None):
    y_fab=y_erec=None
    search=list(mto_texts)+[(txt,x,y) for _,txt,x,y in (all_texts or [])]
    for txt,x,y in search:
        tu=txt.upper()
        if "FABRICATION MATERIALS" in tu:
            if y_fab is None or y>y_fab: y_fab=y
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
    return y_fab+25, (y_end-5 if y_end is not None else y_fab-300)

def find_lineno(mto_texts, all_texts=None):
    search=all_texts if all_texts else mto_texts
    mto_ys=[y for _,_,y in mto_texts]
    y_min=min(mto_ys) if mto_ys else 0
    EXCL={"ISSUED FOR","APPROVED","REVIEW","DRAWING","NOTES","DESCRIPTION",
          "DATE","BY APP","PIPING ISO","SHEET NO","DESIGN CODE","STRESS CAT",
          "TEST PRESS","OPER. PRESS","DES. PRESS","INSULATION","TRACING",
          "FACILITY","LINE NO","LINE NUMBER","P&ID","MODULE"}
    best,bs="UNKNOWN",-9999
    for item in search:
        txt,x,y=(item[1],item[2],item[3]) if len(item)==4 else (item[0],item[1],item[2])
        # Mo rong y range: iso title block co the cao hon 50 (vi du y=51 trong GT_1)
        if not ((y<150 and y>-800) or (y<y_min-5)): continue
        if len(txt)<4: continue
        if any(k in txt.upper() for k in EXCL): continue
        if txt in ("N/A","OF","Y","-","--") or "%%" in txt: continue
        if not _RE_ALPHA.search(txt) and '"' not in txt: continue
        # Loai bo duong dan file (chua :\ hoac :/)
        if (':\\' in txt or ':/' in txt or
            txt.startswith('C:\\') or txt.startswith('/home')): continue
        score=txt.count('-')*10+len(txt)
        if _RE_ALPHA.search(txt) and _RE_DIGIT.search(txt): score+=20
        if '"' in txt or "'" in txt: score+=15
        if _RE_LINENO.search(txt): score+=40
        if score>bs: best,bs=txt,score
    return best

# --- TRICH XUAT DU LIEU ---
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
    SKIP={"FABRICATION MATERIALS","ERECTION MATERIALS","COMPONENT DESCRIPTION",
          "PT","NO","QTY","N.S.","PIECE","CUT","LENGTH","WEIGHT","ITEM CODE",
          "REMARKS","VALVES / IN-LINE ITEMS","SPECIALTY ITEMS","INSTRUMENTS","FLANGES","FITTINGS",
          "SUPPORTS","GASKETS","BOLTS","PIPE","OTHERS"}
    # Cap gap_min at 2.0: actual continuation-line spacing in CAD drawings is
    # ~3.5-4.0 units regardless of how many items the sheet has.  When there
    # are very few items (large row_gap) the fraction row_gap*0.25 can exceed
    # the real spacing and miss continuation lines entirely.
    gap_min=max(0.5,min(row_gap*0.25,2.0)); gap_max=min(15.0,row_gap*2.0)
    parts=[]; seen={main_txt}; cur_y=main_y
    for _ in range(6):
        best_txt=best_y=None; best_g=999
        for txt,x,y in mto_texts:
            gap=cur_y-y
            if gap_min<gap<gap_max and abs(x-x_desc)<xtol and txt not in seen:
                if txt.strip().upper().rstrip(': ') in SKIP: continue
                if _BRACKET_PAT.match(txt.strip()): continue
                if has_ptno_at_y(no_list,x_no,y): continue
                if _has_pt_between(no_list,x_no,cur_y,y): continue
                if gap<best_g: best_txt,best_y,best_g=txt,y,gap
        if best_txt is None: break
        parts.append(best_txt); seen.add(best_txt); cur_y=best_y
    return " ".join(parts) if parts else None

def calc_row_gap(no_list):
    ys=[y for _,_,y in no_list]
    if len(ys)<2: return 4.0
    gaps=sorted(ys[i]-ys[i+1] for i in range(len(ys)-1) if 0.5<ys[i]-ys[i+1]<25.0)
    if not gaps: return 4.0
    half=max(1,len(gaps)//2)
    return sum(gaps[:half])/half

def calc_ytols(no_list):
    n=len(no_list); ys=[i[2] for i in no_list]; result=[]
    for i in range(n):
        ga=(ys[i-1]-ys[i]) if i>0   else 999.0
        gb=(ys[i]-ys[i+1]) if i<n-1 else 999.0
        result.append(max(1.5,min(6.0,min(ga,gb)/2.0)))
    return result

_PIPE_EXCL = {"PIPE SHOE","PIPE SUPPORT","PIPE CLAMP","PIPE HANGER",
              "PIPE RACK","PIPE GUIDE","PIPE ANCHOR","PIPE CAP"}

@lru_cache(maxsize=8192)
def subsec_from_desc(desc):
    d=desc.upper()
    # --- PIPE when leading modifier is a pipe-making method ---
    # e.g. "SEAMLESS, PIPE, ASME B36.10, ASTM A106 GR. B, ..." -> PIPE
    if re.match(r'^(SEAMLESS|SMLS|ERW|EFW|HFW|LSAW|SSAW|SAW|WELDED|DRAWN|'
                r'CENTRIFUGAL|CAST|FORGED)[,\s]+PIPE\b', d):
        return "PIPE"
    # --- QUICK COUPLING / COUPLING at start -> FITTINGS (before FLANGE/GASKET) ---
    if re.match(r'^(QUICK\s+COUPLING|(HALF\s+|FULL\s+)?COUPLING|UNION)\b', d):
        return "FITTINGS"
    # --- BUTTERFLY (abbreviated "BUT LP WAF" etc.) -> VALVES ---
    # Must run before GASKET check: "BUT LP WAF ... BUILT-IN GASKETS, ..." is a valve.
    if re.match(r'^(BUT|BUTTERFLY)[,\s]+(VALVE|LP|LUG|WAF|WAFER|GEAR|LEVER|'
                r'HP|MP|DISC|CL|CLASS|EN|API|ASME|ANSI|MSS|150|300|600|900)\b', d):
        return "VALVES / IN-LINE ITEMS"
    # --- Valve type o DAU desc (khong co tu "VALVE" sau) -> VALVES ---
    # Vi du: "GATE FM END RP, MSS SP-80, ... UNION BONNET, ... HANDWHEEL"
    #        "BALL RB FE, ASME B16.34, ... LEVER OPERATED"
    if re.match(r'^(GATE|GLOBE|CHECK|BALL|PLUG|NEEDLE|DIAPHRAGM|ANGLE|'
                r'PISTON|PINCH|KNIFE|SLIDE|FOOT|NON[\s\-]?RETURN|'
                r'SWING\s+CHECK|LIFT\s+CHECK|WAFER\s+CHECK|DUAL\s+PLATE|'
                r'SAFETY\s+RELIEF|PRESSURE\s+RELIEF|BREATHER)\b', d):
        if re.search(r'\b(MSS\s*SP|API\s*\d|ASME\s*B16\.34|B16\-34|'
                     r'BONNET|WEDGE|TRIM|STEM|DISC|SEAT|'
                     r'LEVER|HANDWHEEL|GEAR\s+OPERAT|HAND\s+WHEEL|'
                     r'PACK(?:ING|ED)?\s*[:\s]|'
                     r'150\s*LBS|300\s*LBS|600\s*LBS|900\s*LBS|'
                     r'CL\.?\s*\d{3}|CLASS\s*\d{3}|VALVE)\b', d):
            return "VALVES / IN-LINE ITEMS"
    # --- GASKETS (truoc FITTINGS) ---
    # Only match when GASKET/GKT is a leading item. The substring variant
    # ("GASKET" anywhere) is kept as fallback AFTER FLANGE/VALVE checks.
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
    # --- SPECIALTY ITEMS (field-installed inline devices, khong phai valve) ---
    if any(k in d for k in [
        # Strainers tam thoi (startup)
        "STEAM TRAP",
        # Khop noi / giam chan
        "EXPANSION JOINT","FLEX JOINT","BELLOWS","SWIVEL JOINT",
        # An toan / ap suat
        "RUPTURE DISC","RUPTURE DISK","BURSTING DISC","BURSTING DISK",
        "FLAME ARREST","DETONATION ARREST","DEFLAGRATION ARREST",
        # Cach ly duong ong
        "SPECTACLE BLIND","SPEC. BLIND","BLANKING DISC","BLANKING DISK",
        "PADDLE BLIND","SPADE BLIND","RING SPACER","PIPE SPACER",
        # Khai thac / thi cong
        "PIG LAUNCHER","PIG RECEIVER","PIG TRAP","PIGTRAP",
        # Tron / giam chan dong
        "STATIC MIXER","INLINE MIXER","IN-LINE MIXER",
        "PULSATION DAMPER","PULSATION DAMPENER","SURGE SUPPRESSOR","SURGE DAMPENER",
        # Quan sat / lay mau
        "SIGHT GLASS","SIGHT FLOW","FLOW INDICATOR GLASS",
        "SAMPLE COOLER","SAMPLE POINT",
        # Am thanh
        "SILENCER","NOISE ATTENUATOR",
        # Ong mem / khop mem
        "FLEXIBLE HOSE","HOSE ASSEMBLY",
        # Chuyen dung khac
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
                             "PRESSURE TRANSMITTER","LEVEL TRANSMITTER","PROBE"]):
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
    # --- BOLTS (priority): desc starting with bolt-material -> BOLTS even if
    # "FLANGE" appears later. Ex: "STUD BOLT 2 NUTS, ..., WELDNECK FLANGE, ..."
    # U-BOLT excluded (handled in SUPPORTS priority below).
    # Also accepts "PIPE (GUIDE|CLAMP|SHOE|SUPPORT|HANGER|ANCHOR)" prefix
    # (e.g. "PIPE GUIDE STUD BOLT 2 NUTS, A193 B7, ..." -> BOLTS).
    _db = re.sub(r'^PIPE\s+(GUIDE|CLAMP|SHOE|SUPPORT|HANGER|ANCHOR|RACK)\s+', '', d)
    if _RE_BOLT_HEAD.match(_db) and not _RE_U_BOLT.search(d):
        return "BOLTS"
    # --- SUPPORTS (priority): desc starting with a clamp/support word ->
    # SUPPORTS, even if "FLANGE" appears later.
    # Ex: "U-CLAMP WELDNECK FLANGE, ..." -> SUPPORTS (clamp is the item).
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
    # --- GASKETS RTJ (sau FLANGES: "FLANGE WN 1500# RTJ" → FLANGES, khong phai GASKETS) ---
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
    _pipe_excl=any(k in d for k in _PIPE_EXCL)
    if not _pipe_excl:
        if "PIPE" in d or _RE_TUBE_ST.match(d) or "TUBING" in d:
            return "PIPE"
    return None

def detect_subsec_map(mto_texts,no_list,x_desc,x_no,extra_texts=None,row_gap=4.0):
    seen=set(); headers=[]
    for txt,x,y in list(mto_texts)+(extra_texts or []):
        h=txt.strip().rstrip(':').strip()
        canonical=_SUBSEC_CANON.get(_norm_subsec(h))
        if canonical:
            key=(round(y,1),canonical)
            if key not in seen: seen.add(key); headers.append((y,canonical))
    headers.sort(key=lambda h:-h[0])
    print(f"    [detect_subsec] {[(round(y,2),h) for y,h in headers]}")
    tiny_below=max(2.0,row_gap*0.5); result={}
    for _,px,py in no_list:
        best_sub,best_d="OTHERS",999
        for hy,htxt in headers:
            if hy>=py:
                d=hy-py
                if d<best_d: best_sub,best_d=htxt,d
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
    # PIPE unit = M: PIPE anywhere in description (not pipe support types)
    _not_pipe_support=not any(k in du for k in ["PIPE SHOE","PIPE CLAMP","PIPE SUPPORT",
                                                  "PIPE HANGER","PIPE GUIDE","PIPE ANCHOR","PIPE CAP"])
    if _not_pipe_support and ("PIPE" in du or "TUBING" in du):
        return "M"
    return "EA"

def parse_qty(raw):
    """Tach so va don vi tu qty DXF. Vi du: '2.0M' -> ('2.0','M'), '40' -> ('40',None)."""
    m=_QTY_UNIT_RE.match((raw or "").strip())
    if m: return m.group(1), m.group(2).upper()
    return (raw or "").strip(), None

def is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol=8.0):
    tv=txt.strip()
    if not tv.isdigit(): return False
    if abs(x-x_no)>no_xtol: return False
    if abs(x-x_size)<no_xtol or abs(x-x_qty)<no_xtol: return False
    if x_item and abs(x-x_item)<no_xtol: return False
    return True

def _extract_items(mto, no_list, x_desc, x_size, x_qty, x_item, x_no,
                   col_xtol, y_erec, subsec_map, subsec_dist_tol, row_gap, line_no, name):
    ytols=calc_ytols(no_list); items=[]
    for i,(no,nx,ny) in enumerate(no_list):
        yt=ytols[i]
        d1=(find_nearest(mto,x_desc,ny,yt,xtol=col_xtol) or "").strip()
        d2=(find_cont(mto,x_desc,ny,d1,no_list,x_no,xtol=col_xtol,row_gap=row_gap) or "").strip()
        s1=(find_nearest(mto,x_size,ny,yt,xtol=col_xtol) or "").strip()
        q_raw=(find_nearest(mto,x_qty,ny,yt,xtol=col_xtol) or "").strip()
        q,q_unit=parse_qty(q_raw)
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
        items.append({"line":line_no,"pt":no,"desc":full_desc,"size":s1,
                       "qty":q,"unit":(q_unit or get_unit(full_desc,q)),
                       "section":sec,"subsec":subsec,"item_code":ic,"source":name})
    return items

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
    # FIX: Luon dung filename lam line_no - tranh find_lineno nhat nham
    # filepath UNC hoac cross-reference line number cua ban ve khac.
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
        qty_list_raw=[(t.strip(),x) for t,x,_ in row_txts
                      if abs(x-x_qty)<xtol and abs(x-x_qty) < abs(x-x_id)]
        qty_list =[t for t,_ in qty_list_raw]  # giu thu tu xuat hien
        # Size (ND): phai xa cac cot khac hon x_nd
        nd_list  =[t.strip() for t,x,_ in row_txts
                   if abs(x-x_nd)<xtol
                   and abs(x-x_nd) < abs(x-x_qty)
                   and abs(x-x_nd) < abs(x-x_desc)
                   and abs(x-x_nd) < abs(x-x_id)
                   and t.strip()!=id_cands[0]]
        desc_list_raw=[(t,x) for t,x,_ in row_txts
                       if x>=x_desc-5.0 and t.strip().upper() not in SKIP_TEXTS
                       and not t.strip().isdigit()
                       and not _LEN_PAT.match(t.strip())
                       and abs(x-x_nd)>5.0]
        if x_code:
            desc_list_raw=[(t,x) for t,x in desc_list_raw if x<x_code-5.0]
        # Group desc texts by x cluster - moi cluster la 1 "cot" logic
        desc_by_cluster = {}
        cluster_step = max(3.0, xtol/3.0)
        for t,x in desc_list_raw:
            ck = round(x/cluster_step)*cluster_step
            desc_by_cluster.setdefault(ck, []).append(t)
        n_items = max((len(v) for v in desc_by_cluster.values()), default=0)
        if n_items == 0:
            continue
        if n_items > 1:
            overlap_rows += 1
        ic_list=[]
        if x_code:
            ic_list=[t.strip() for t,x,_ in row_txts if abs(x-x_code)<xtol]
        for i in range(n_items):
            pt = id_cands[i] if i<len(id_cands) else id_cands[0]
            qty_raw = qty_list[i] if i<len(qty_list) else (qty_list[0] if qty_list else "")
            q,q_unit = parse_qty(qty_raw)
            size = nd_list[i] if i<len(nd_list) else (nd_list[0] if nd_list else "")
            desc_parts=[]
            for ck in sorted(desc_by_cluster.keys()):
                lst = desc_by_cluster[ck]
                if i < len(lst):
                    desc_parts.append(lst[i])
                elif len(lst)==1:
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
    name=orig_name or os.path.basename(filepath)
    print(f"\n  [{name}]")
    all_texts=parse_dxf(filepath)
    if not all_texts: return []
    mto_layer=find_mto_layer(all_texts)
    if not mto_layer:
        print(f"    CANH BAO: Khong tim thay FABRICATION MATERIALS — thu BILL OF MATERIALS fallback...")
        return extract_bom_table(all_texts, name, filepath=filepath)
    mto=[(txt,x,y) for layer,txt,x,y in all_texts if layer==mto_layer]
    print(f"    Layer: {mto_layer!r} | {len(mto)} texts")
    cols=detect_cols(mto)
    if not cols:
        print(f"    LOI: Khong detect duoc cau truc cot — thu BOM fallback...")
        return extract_bom_table(all_texts, name, filepath=filepath)
    x_no,x_desc,x_size,x_qty,x_item=cols
    print(f"    Cot: NO={x_no:.1f} DESC={x_desc:.1f} SIZE={x_size:.1f} QTY={x_qty:.1f}"
          +(f" ITEM={x_item:.1f}" if x_item else ""))
    y_fab,y_erec=detect_sections(mto,all_texts)
    y_top,y_bot=detect_y_range(mto,y_fab)
    print(f"    Y: {y_bot:.1f}-{y_top:.1f} FAB={y_fab:.1f} EREC={y_erec:.1f}")
    # FIX: Dung filename lam line_no -> tranh mis-attribution
    line_no=_dwg_name_to_lineno(name)
    title_lineno=find_lineno(mto,all_texts)
    if title_lineno != 'UNKNOWN':
        print(f"    Line (title block): {title_lineno}")
    print(f"    Line (su dung tu filename): {line_no}")
    col_sep=abs(x_size-x_no)
    no_xtol=min(max(3.0,col_sep*0.15),12.0)
    col_xtol=min(max(8.0,col_sep*0.25),20.0)
    no_list=[(txt.strip(),x,y) for txt,x,y in mto
             if is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol) and y_bot<y<y_top]
    no_list.sort(key=lambda t:-t[2])
    print(f"    Muc: {len(no_list)} | col_sep={col_sep:.1f} no_xtol={no_xtol:.1f} xtol={col_xtol:.1f}")
    if not no_list:
        print(f"    [fallback] Tim tren tat ca {len(all_texts)} texts...")
        _all_xy=[(txt,x,y) for _,txt,x,y in all_texts]
        no_list=[(txt.strip(),x,y) for txt,x,y in _all_xy
                 if is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol) and y_bot<y<y_top]
        no_list.sort(key=lambda t:-t[2])
        print(f"    [fallback] {len(no_list)}")
        if no_list: mto=_all_xy
    if not no_list: return []
    row_gap=calc_row_gap(no_list)
    print(f"    row_gap={row_gap:.2f}")
    _all_xy=[(txt,x,y) for _,txt,x,y in all_texts]
    subsec_map=detect_subsec_map(mto,no_list,x_desc,x_no,extra_texts=_all_xy,row_gap=row_gap)
    _scnts={}
    for sv,sd in subsec_map.values(): _scnts[sv]=_scnts.get(sv,0)+1
    print(f"    Subsec: {_scnts}")
    subsec_dist_tol=max(25.0,row_gap*6.0)
    items=_extract_items(mto,no_list,x_desc,x_size,x_qty,x_item,x_no,
                         col_xtol,y_erec,subsec_map,subsec_dist_tol,row_gap,line_no,name)
    nm_items=extract_new_materials(all_texts,line_no,name)
    if nm_items:
        print(f"    New Materials: {len(nm_items)} muc"); items.extend(nm_items)
    return items

def extract_new_materials(all_texts, line_no, source_name):
    nm_headings=[(layer,txt,x,y) for layer,txt,x,y in all_texts
                 if "NEW MATERIALS" in txt.upper()
                 and "FABRICATION" not in txt.upper()
                 and "ERECTION" not in txt.upper()]
    if not nm_headings: return []
    results=[]
    for nm_layer,nm_txt,nm_x,nm_y in nm_headings:
        scan_texts=[(txt,x,y) for layer,txt,x,y in all_texts
                    if layer==nm_layer and nm_y-240<=y<=nm_y+5]
        if len(scan_texts)<3: continue
        cols=detect_cols(scan_texts)
        if not cols: continue
        x_no,x_desc,x_size,x_qty,x_item=cols
        col_sep=abs(x_size-x_no)
        no_xtol=min(max(3.0,col_sep*0.15),12.0)
        col_xtol=min(max(8.0,col_sep*0.25),20.0)
        sample_nos=[(txt.strip(),x,y) for txt,x,y in scan_texts
                    if is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol) and nm_y-240<=y<=nm_y+2]
        sample_nos.sort(key=lambda t:-t[2])
        row_gap=calc_row_gap(sample_nos) if len(sample_nos)>=2 else 4.0
        y_bot=nm_y-max(120.0,row_gap*30)
        nm_texts=[(txt,x,y) for txt,x,y in scan_texts if y>=y_bot]
        no_list=[(txt.strip(),x,y) for txt,x,y in nm_texts
                 if is_ptno(txt,x,x_no,x_size,x_qty,x_item,no_xtol) and y_bot<y<nm_y+2]
        no_list.sort(key=lambda t:-t[2])
        if not no_list: continue
        row_gap=calc_row_gap(no_list)
        subsec_map=detect_subsec_map(nm_texts,no_list,x_desc,x_no,row_gap=row_gap)
        item_xtol=col_xtol
        if x_item and abs(x_item-x_size)<col_xtol:
            item_xtol=max(4.0,abs(x_item-x_size)*0.6)
        ytols=calc_ytols(no_list)
        for idx,(no,nx,ny) in enumerate(no_list):
            yt=ytols[idx]
            d1=(find_nearest(nm_texts,x_desc,ny,yt,xtol=col_xtol) or "").strip()
            d2=(find_cont(nm_texts,x_desc,ny,d1,no_list,x_no,xtol=col_xtol,row_gap=row_gap) or "").strip()
            s1=(find_nearest(nm_texts,x_size,ny,yt,xtol=col_xtol) or "").strip()
            q_raw=(find_nearest(nm_texts,x_qty,ny,yt,xtol=col_xtol) or "").strip()
            q,q_unit=parse_qty(q_raw)
            ic=((find_nearest(nm_texts,x_item,ny,yt,xtol=item_xtol) or "") if x_item else "").strip()
            full_desc=(d1+" / "+d2) if d2 else d1
            if not full_desc: continue
            h_sub,h_dist=subsec_map.get(round(ny,1),("OTHERS",999))
            subsec=subsec_from_desc(full_desc) or h_sub
            results.append({"line":line_no,"pt":no,"desc":full_desc,"size":s1,
                             "qty":q,"unit":(q_unit or get_unit(full_desc,q)),
                             "section":"NEW MATERIALS","subsec":subsec,
                             "item_code":ic,"source":source_name})
    return results

# --- XUAT EXCEL ---
def st(cell,bold=False,sz=9,fc=None,bg=None,h="left",wrap=False,indent=0):
    cell.font=_font(bold,sz,fc)
    if bg and bg!="00000000": cell.fill=_fill(bg)
    cell.alignment=_align(h,wrap,indent)
    cell.border=_BDR

def _rh(desc,extra="",wd=62,we=35):
    desc_lines=max(1,-(-len(desc)//wd)) if desc else 1
    if extra and '\n' in extra:
        extra_lines=extra.count('\n')+1
    elif extra:
        extra_lines=max(1,-(-len(extra)//we))
    else:
        extra_lines=1
    return max(14,min(max(desc_lines,extra_lines)*14,200))

def _make_ws(wb,has_item,is_merged):
    ws=wb.active; ws.title="MTO"
    if is_merged:
        # LINE NUMBERS col: 40 de hien thi du ten ban ve
        cols=list(zip("ABCDEFGH",[7,75,16,10,8,20,20,40])) if has_item else \
             list(zip("ABCDEFG", [7,75,16,10,8,20,40]))
    else:
        cols=list(zip("ABCDEFG",[7,75,16,10,8,20,22])) if has_item else \
             list(zip("ABCDEF", [7,75,16,10,8,20]))
    for col,w in cols: ws.column_dimensions[col].width=w
    return ws,chr(64+len(cols)),has_item

def _write_section(ws,items,label,bg,has_item,last,row,is_merged):
    if not items: return row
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
        desc=item["desc"]
        desc_lines=max(1,-(-len(desc)//75))  # ceil(len/75) theo do rong cot B=75
        if is_merged:
            ls,_=_fmt_linenos(item["lines"])
            ln_lines=_vis_lines(ls,col_w=38)  # tinh ca wrap theo col width=40
            v=[str(no),desc,item["size"],item["qty_str"],item["unit"],ss]
            a=["center","left","center","center","center","center"]
            if has_item: v.append(item.get("item_code","")); a.append("left")
            v.append(ls); a.append("left")
            ws.row_dimensions[row].height=max(desc_lines,ln_lines)*14
        else:
            v=[str(no),desc,item["size"],item.get("qty_str",item["qty"]),item["unit"],ss]
            a=["center","left","center","center","center","center"]
            if has_item: v.append(item.get("item_code","")); a.append("left")
            ws.row_dimensions[row].height=max(14,desc_lines*14)
        lineno_col=len(v)  # cot cuoi = LINE NUMBERS (chi co trong merged)
        for j,(vv,aa) in enumerate(zip(v,a),1):
            # wrap=True cho cot DESC (j==2) va cot LINE NUMBERS (j==lineno_col, merged)
            wrap=(j==2) or (is_merged and j==lineno_col)
            c=ws.cell(row=row,column=j,value=vv); st(c,sz=9,bg=bg2,h=aa,wrap=wrap)
        row+=1; no+=1; alt=not alt
    return row

def _split_fab_erec(all_items):
    """Chia items thanh FAB va EREC dung phuong phap lai (hybrid):
    1. section=ERECTION MATERIALS (y-position dung) -> EREC
    2. section=NEW MATERIALS (khong co y-position) -> dung _is_erec_item
    3. FLANGES (uu tien truoc section):
       - BLIND FLANGE -> luon EREC (lap ngoai truoi, khong han tai xuong)
       - WN / SO / SW / Threaded Flange -> luon FAB (han vao pipe tai xuong)
    4. section=FABRICATION MATERIALS:
       - GASKETS/BOLTS/SPECIALTY/INSTRUMENTS -> luon EREC
       - VALVES / IN-LINE ITEMS -> luon EREC (valve co tag so luon lap ngoai truong)
       - SUPPORTS -> dung _is_erec_item: L-TYPE/U-BOLT/GUIDE -> EREC,
         SHOE/DUMMY/TRUNNION/WEAR PAD -> FAB (han tai xuong)
       - Con lai -> FAB"""
    _ALWAYS_EREC={"GASKETS","BOLTS","SPECIALTY ITEMS","INSTRUMENTS","VALVES / IN-LINE ITEMS"}
    fab=[]; erec=[]
    for i in all_items:
        subsec   = i.get("subsec","")
        desc_up  = i.get("desc","").upper()
        # --- FLANGES: xu ly truoc section (quan trong: ap quy tac ky thuat, khong theo vi tri Y) ---
        if subsec == "FLANGES":
            (erec if "BLIND" in desc_up else fab).append(i)
            continue
        sec=i.get("section","").upper()
        if "ERECTION" in sec:
            erec.append(i)
        elif "NEW MATERIALS" in sec:
            (erec if _is_erec_item(i) else fab).append(i)
        else:
            # FABRICATION section
            if subsec in _ALWAYS_EREC:
                erec.append(i)
            elif subsec == "SUPPORTS":
                (erec if _is_erec_item(i) else fab).append(i)
            else:
                fab.append(i)
    return fab,erec

def _save_wb(wb,out_path):
    try: wb.save(out_path)
    except PermissionError:
        alt=out_path.replace(".xlsx",f"_{int(time.time())}.xlsx")
        print(f"  [CANH BAO] File dang mo! Luu vao: {os.path.basename(alt)}")
        wb.save(alt)

def write_xlsx(all_items,out_path,source_files,title="MATERIAL TAKE-OFF (MTO)"):
    has_item=any(i.get("item_code","") for i in all_items)
    wb=openpyxl.Workbook(); ws,last,_=_make_ws(wb,has_item,False)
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
        c=ws.cell(row=row,column=j,value=h); st(c,bold=True,sz=10,fc=C_HDR_FG,bg=C_HDR_BG,h=a,wrap=True)
    ws.row_dimensions[row].height=30; row+=1
    fab,erec=_split_fab_erec(all_items)
    row=_write_section(ws,fab,"FABRICATION MATERIALS",C_FAB_BG,has_item,last,row,False)
    row=_write_section(ws,erec,"ERECTION MATERIALS",C_EREC_BG,has_item,last,row,False)
    ws.row_dimensions[row].height=6; row+=1
    ws.merge_cells(f"A{row}:{last}{row}")
    names=", ".join(os.path.splitext(os.path.basename(f))[0] for f in source_files)
    foot=f"Source: {names} | Auto-generated by mto_from_dxf.py"
    c=ws.cell(row=row,column=1,value=foot)
    c.font=Font(name="Arial",size=8,italic=True,color=C_FOOT_FG)
    c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
    ws.row_dimensions[row].height=max(14,min(-(-len(foot)//90)*12,50))
    ws.freeze_panes="A4"; _save_wb(wb,out_path)

def write_xlsx_merged(merged_items,out_path,source_names):
    has_item=any(m.get("item_code","") for m in merged_items)
    wb=openpyxl.Workbook(); ws,last,_=_make_ws(wb,has_item,True)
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
    names=", ".join(source_names); src=f"Tong hop tu {len(source_names)} ban ve: {names}"
    ws.merge_cells(f"A{row}:{last}{row}")
    c=ws.cell(row=row,column=1,value=src)
    st(c,sz=9,bg=C_LINE_BG,h="left",wrap=True)
    ws.row_dimensions[row].height=max(16,min(-(-len(src)//100)*14,80)); row+=1
    for j,(h,a) in enumerate(zip(hdrs,alns),1):
        c=ws.cell(row=row,column=j,value=h); st(c,bold=True,sz=10,fc=C_HDR_FG,bg=C_HDR_BG,h=a,wrap=True)
    ws.row_dimensions[row].height=30; row+=1
    fab,erec=_split_fab_erec(merged_items)
    row=_write_section(ws,fab,"FABRICATION MATERIALS",C_FAB_BG,has_item,last,row,True)
    row=_write_section(ws,erec,"ERECTION MATERIALS",C_EREC_BG,has_item,last,row,True)
    ws.row_dimensions[row].height=6; row+=1
    ws.merge_cells(f"A{row}:{last}{row}")
    foot=f"Source: {names} | Auto-generated by mto_from_dxf.py"
    c=ws.cell(row=row,column=1,value=foot)
    c.font=Font(name="Arial",size=8,italic=True,color=C_FOOT_FG)
    c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
    ws.row_dimensions[row].height=max(14,min(-(-len(foot)//100)*12,50))
    ws.freeze_panes="A4"; _save_wb(wb,out_path)

# --- GOP DU LIEU ---
def _qty_to_float(s):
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
    if val==int(val): return str(int(val))
    return f"{val:.3f}".rstrip('0').rstrip('.')

def _desc_merge_key(desc):
    """Chuan hoa mo ta de dung lam key gop.
    FIX 2025: bo TAT CA separator (whitespace,',./-:') -> merge key khong nhay cam voi
    typo whitespace/comma giua cac ban ve. Vd: 'S-20, 150 LBS' va 'S-20 150 LBS' merge ok."""
    d = desc.upper()
    d = re.sub(r',?\s*\bID\s*NO\.?:?\s*\S+', '', d, flags=re.I)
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
        merged[key]["qty"]+=_qty_to_float(item["qty"])
        if item["line"] not in merged[key]["lines"]: merged[key]["lines"].append(item["line"])
    result=list(merged.values())
    for m in result: m["qty_str"]=fmt_qty(m["qty"],m["unit"])
    return result

# --- MAIN ---
def _extract_one(f):
    """Worker: parse a single DXF file. Safe for ProcessPoolExecutor."""
    try:
        return (f, extract_mto(f))
    except Exception as e:
        return (f, None)

# ============================================================
# FIX 2025: Hybrid LISP-first + Self-validation + Auto-diff
# ============================================================
_PY_FOOTER_MARKERS = ("Auto-generated by mto_from_dwg.py",
                      "Auto-generated by mto_from_dxf.py")

def _lisp_mto_xlsx_path(dxf_path):
    """File LISP _MTO.xlsx canh DXF (neu co va KHONG phai do Python tao)."""
    if not dxf_path:
        return None
    base = os.path.splitext(dxf_path)[0]
    cand = base + "_MTO.xlsx"
    if not os.path.exists(cand):
        return None
    try:
        wb = openpyxl.load_workbook(cand, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        for r in range(max(1, ws.max_row - 30), ws.max_row + 1):
            for c in range(1, min(ws.max_column, 4) + 1):
                v = ws.cell(r, c).value
                if v and any(m in str(v) for m in _PY_FOOTER_MARKERS):
                    wb.close(); return None
        wb.close()
    except Exception:
        return None
    return cand

def _load_lisp_items(xlsx_path, dxf_name):
    SUBSEC_MARKERS = {'PIPE', 'FITTINGS', 'FLANGES', 'GASKETS', 'BOLTS',
                      'VALVES / IN-LINE ITEMS', 'VALVES', 'SPECIALTY ITEMS',
                      'INSTRUMENTS', 'SUPPORTS', 'OTHERS'}
    SECTION_MARKERS = {'FABRICATION MATERIALS', 'ERECTION MATERIALS', 'NEW MATERIALS'}
    items = []
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    except Exception:
        return []
    line_no = ''
    for ws in wb.worksheets:
        cur_subsec = None; cur_section = ''
        for r in range(1, min(ws.max_row, 6) + 1):
            for c in range(1, min(ws.max_column, 3) + 1):
                v = str(ws.cell(r, c).value or '').strip()
                if 'LINE NUMBER' in v.upper() and ':' in v:
                    parts = v.split(':', 1)
                    if len(parts) > 1:
                        line_no = re.sub(r'\s+', ' ', parts[1].strip()).strip()
        for r in range(1, ws.max_row + 1):
            row = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            non_empty = [(c+1, v) for c, v in enumerate(row) if v not in (None, '', ' ')]
            if not non_empty:
                continue
            if len(non_empty) == 1:
                val = str(non_empty[0][1]).strip().upper()
                if val in SUBSEC_MARKERS:
                    cur_subsec = val; continue
                if val in SECTION_MARKERS:
                    cur_section = val.replace(' MATERIALS', ''); continue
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
                'line': line_no, 'source': dxf_name + '.dxf',
                'pt': pt, 'item_code': item_code,
            })
    try: wb.close()
    except: pass
    return items

def _qty_to_float(s):
    """Audit-only: chuyen qty string thanh float, 0 neu fail.
    (parse_qty trong mto_from_dxf.py tra ve tuple, khac voi mto_from_dwg.py)"""
    raw = str(s or '').replace(',', '').strip()
    m = re.search(r'\d+\.?\d*|\.\d+', raw)
    if not m: return 0.0
    try: return float(m.group())
    except: return 0.0

def _validate_item(item):
    warns = []
    desc = (item.get('desc') or '').strip()
    size = (item.get('size') or '').strip()
    qty_raw = item.get('qty', '')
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
        expected = subsec_from_desc(desc)
        if expected and expected != subsec:
            warns.append(f'subsec mismatch (file={subsec}, classifier={expected})')
    except Exception:
        pass
    if du.count('ASTM A') > 1 and 'GALVANIZED AS PER' not in du:
        warns.append('multiple ASTM specs (concat bug?)')
    if du.count('ASME B16') > 2:
        warns.append('multiple ASME B16 specs (concat bug?)')
    return warns

def _norm_for_diff(d):
    if d is None: return ''
    return re.sub(r'[\s,\-/:.]+', '', str(d).upper())

def _diff_items(lisp_items, py_items):
    def index(items):
        idx = {}
        for it in items:
            k = (_norm_for_diff(it.get('desc'))[:80], _norm_for_diff(it.get('size')))
            idx.setdefault(k, []).append(it)
        return idx
    lisp_idx = index(lisp_items); py_idx = index(py_items)
    diffs = []
    for k in sorted(set(lisp_idx) | set(py_idx)):
        ls = lisp_idx.get(k, []); ps = py_idx.get(k, [])
        if ls and not ps:
            for it in ls:
                diffs.append({'kind': 'missing_in_py', 'desc': it['desc'],
                              'size': it['size'], 'qty': it['qty']})
        elif ps and not ls:
            for it in ps:
                diffs.append({'kind': 'phantom_in_py', 'desc': it['desc'],
                              'size': it['size'], 'qty': it['qty']})
        else:
            lq = sum(_qty_to_float(x.get('qty', 0) or 0) for x in ls)
            pq = sum(_qty_to_float(x.get('qty', 0) or 0) for x in ps)
            if abs(lq - pq) > 0.01:
                diffs.append({'kind': 'qty_mismatch', 'desc': ls[0]['desc'],
                              'size': ls[0]['size'], 'qty': f'lisp={lq}, py={pq}'})
    return diffs

def _write_audit_sheets(out_path, hybrid_stats, warnings, diffs):
    if not os.path.exists(out_path):
        return
    try:
        wb = openpyxl.load_workbook(out_path)
    except Exception:
        return
    for name in ['AUDIT_HYBRID', 'AUDIT_WARN', 'AUDIT_DIFF']:
        if name in wb.sheetnames:
            wb.remove(wb[name])
    ws = wb.create_sheet('AUDIT_HYBRID')
    ws.append(['DRAWING', 'SOURCE', 'NUM_ITEMS', 'NOTE'])
    for c in range(1, 5): ws.cell(1, c).font = Font(bold=True)
    for d in hybrid_stats:
        ws.append([d['drawing'], d['source'], d['num_items'], d.get('note', '')])
    for col, w in zip('ABCD', [40, 18, 12, 50]): ws.column_dimensions[col].width = w
    ws = wb.create_sheet('AUDIT_WARN')
    ws.append(['DRAWING', 'DESC', 'SIZE', 'QTY', 'SUBSEC', 'WARNINGS'])
    for c in range(1, 7): ws.cell(1, c).font = Font(bold=True)
    for w in warnings:
        ws.append([w['drawing'], w['desc'][:120], w['size'], w['qty'],
                   w['subsec'], '; '.join(w['warns'])])
    for col, w_ in zip('ABCDEF', [30, 80, 12, 8, 22, 60]): ws.column_dimensions[col].width = w_
    ws = wb.create_sheet('AUDIT_DIFF')
    ws.append(['DRAWING', 'KIND', 'DESC', 'SIZE', 'QTY_INFO'])
    for c in range(1, 6): ws.cell(1, c).font = Font(bold=True)
    for d in diffs:
        ws.append([d['drawing'], d['kind'], d['desc'][:120],
                   d.get('size', ''), str(d.get('qty', ''))])
    for col, w_ in zip('ABCDE', [30, 18, 80, 12, 30]): ws.column_dimensions[col].width = w_
    try:
        wb.save(out_path)
    except PermissionError:
        wb.save(out_path.replace('.xlsx', f'_{int(time.time())}.xlsx'))


def main(files, jobs=None, no_cache=False, no_hybrid=False, no_validate=False):
    import time as _time
    print(f"\n{'='*60}\n  MTO FROM DXF v4.2 - {len(files)} file (Hybrid + Audit)\n{'='*60}")
    _t_start = _time.time()
    _t_extract = _time.time()

    # FIX 2025: Item-level cache - skip extract neu DXF khong doi
    if no_cache is False and os.environ.get('MTO_NO_CACHE', '').lower() in ('1','true','yes'):
        no_cache = True
    if no_hybrid is False and os.environ.get('MTO_NO_HYBRID', '').lower() in ('1','true','yes'):
        no_hybrid = True
    if no_validate is False and os.environ.get('MTO_NO_VALIDATE', '').lower() in ('1','true','yes'):
        no_validate = True

    # Hybrid: detect LISP _MTO.xlsx alongside DXF
    lisp_items_per_file = {}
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
            print(f"  Hybrid: {len(lisp_items_per_file)}/{len(files)} file co LISP _MTO.xlsx")

    cached_items = {}
    files_to_process = []
    _force_diff = os.environ.get('MTO_FORCE_DIFF', '').lower() in ('1','true','yes')
    if _force_diff:
        print("  [MTO_FORCE_DIFF=1] Chay Python parser cho TAT CA file de diff")
    if not no_cache:
        for f in files:
            c = _items_cache_load(f)
            if c is not None:
                cached_items[f] = c
        if cached_items:
            print(f"  Item cache hit: {len(cached_items)}/{len(files)} file")
    for f in files:
        if f in lisp_items_per_file and not _force_diff:
            continue
        if f not in cached_items:
            files_to_process.append(f)

    all_items=[]; ok_files=[]
    fresh_items_per_file = {}
    # Files needing extraction (vs cached)
    files_extract = files_to_process

    # Parse in parallel when processing >1 file: DXF parsing is pure-CPU,
    # benefits linearly from multiprocessing on multi-core machines.
    if len(files_to_process) > 1 and (jobs is None or jobs != 1):
        try:
            from concurrent.futures import ProcessPoolExecutor
            import multiprocessing
            n = jobs or min(len(files_to_process), multiprocessing.cpu_count())
            with ProcessPoolExecutor(max_workers=n) as ex:
                results = list(ex.map(_extract_one, files_to_process))
            for f, items in results:
                if items:
                    fresh_items_per_file[f] = items
                    print(f"    -> {len(items)} muc  ({os.path.basename(f)})")
                else:
                    print(f"    -> SKIP          ({os.path.basename(f)})")
        except Exception as e:
            print(f"  [WARN] Parallel failed ({e}), falling back to serial")
            fresh_items_per_file.clear()
            for f in files_to_process:
                items=extract_mto(f)
                if items: fresh_items_per_file[f] = items; print(f"    -> {len(items)} muc")
                else: print(f"    -> SKIP")
    else:
        for f in files_to_process:
            items=extract_mto(f)
            if items: fresh_items_per_file[f] = items; print(f"    -> {len(items)} muc")
            else: print(f"    -> SKIP")

    # Save cache + assemble final
    if not no_cache:
        for f, items in fresh_items_per_file.items():
            _items_cache_save(f, items)

    for f in files:
        items = (lisp_items_per_file.get(f)
                 or cached_items.get(f)
                 or fresh_items_per_file.get(f))
        if items:
            all_items.extend(items)
            ok_files.append(f)
            base = os.path.splitext(os.path.basename(f))[0]
            if f in lisp_items_per_file:
                src = 'LISP (authoritative)'
            elif f in cached_items:
                src = 'Python (cached)'
            else:
                src = 'Python (extracted)'
            hybrid_stats.append({'drawing': base, 'source': src,
                                 'num_items': len(items), 'note': ''})

    if not all_items:
        print("\n[LOI] Khong co du lieu!"); return None
    _dt_extract = _time.time() - _t_extract
    _t_write = _time.time()
    out_dir=os.path.dirname(os.path.abspath(ok_files[0])); out_paths=[]
    def _per_file_out_name(base, fpath):
        if fpath in lisp_items_per_file:
            return base + "_MTO_PY.xlsx"
        return base + "_MTO.xlsx"
    if len(ok_files)==1:
        b = os.path.splitext(os.path.basename(ok_files[0]))[0]
        op=os.path.join(out_dir, _per_file_out_name(b, ok_files[0]))
        write_xlsx(all_items,op,ok_files); out_paths.append(op)
    else:
        for f in ok_files:
            base_n = os.path.splitext(os.path.basename(f))[0]
            items=[i for i in all_items if os.path.splitext(i["source"])[0]==base_n]
            op=os.path.join(out_dir, _per_file_out_name(base_n, f))
            write_xlsx(items,op,[f]); out_paths.append(op)
        merged=merge_items(all_items)
        dup=sum(1 for m in merged if len(m["lines"])>1)
        print(f"\n  Gop: {len(all_items)} -> {len(merged)} loai ({dup} cong don)")
        op=os.path.join(out_dir,"MTO_TONG_HOP.xlsx")
        write_xlsx_merged(merged,op,[os.path.basename(f) for f in ok_files]); out_paths.append(op)
        # Audit: validate + diff -> AUDIT sheets
        if not no_validate:
            warnings_list = []; diff_list = []
            for it in all_items:
                ws_ = _validate_item(it)
                if ws_:
                    src_b = os.path.splitext(it.get('source', '?'))[0]
                    warnings_list.append({'drawing': src_b, 'desc': it.get('desc', ''),
                                          'size': it.get('size', ''), 'qty': it.get('qty', ''),
                                          'subsec': it.get('subsec', ''), 'warns': ws_})
            for f in files:
                lisp_it = lisp_items_per_file.get(f)
                py_it = cached_items.get(f) or fresh_items_per_file.get(f)
                if lisp_it and py_it:
                    base_n = os.path.splitext(os.path.basename(f))[0]
                    for d in _diff_items(lisp_it, py_it):
                        d['drawing'] = base_n; diff_list.append(d)
            _write_audit_sheets(op, hybrid_stats, warnings_list, diff_list)
            print(f"\n  AUDIT: {len(warnings_list)} warning, {len(diff_list)} diff Python<->LISP")
    _dt_write = _time.time() - _t_write
    _dt_total = _time.time() - _t_start
    print(f"\n{'='*60}\n  XONG! {len(ok_files)} file -> {len(out_paths)} Excel")
    for p in out_paths: print(f"  {p}")
    print(f"\n  TIMING: Extract={_dt_extract:.1f}s | Write={_dt_write:.1f}s | "
          f"TOTAL={_dt_total:.1f}s  ({_dt_total/max(1,len(files)):.1f}s/file)")
    print(f"{'='*60}")
    return out_paths

if __name__=="__main__":
    if len(sys.argv)>1:
        files=sys.argv[1:]
    else:
        import tkinter as tk
        from tkinter import filedialog
        root=tk.Tk(); root.withdraw()
        files=list(filedialog.askopenfilenames(
            title="Chon file DXF",filetypes=[("DXF","*.dxf"),("All","*.*")]))
        if not files: sys.exit(0)
    out_paths=main(files)
    if out_paths:
        import subprocess
        subprocess.Popen(["start","",out_paths[-1]],shell=True)
