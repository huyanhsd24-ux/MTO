#!/usr/bin/env python3
"""
mto_merge_web.py - Web-optimized version of MTO merger
- Reads CSV and Excel (xlsx) MTO files
- Merges items by (desc, size, unit) -> sum QTY
- Outputs a formatted Excel file with SUMMARY + per-line sheets
- Prints stats as TOTAL_ITEMS:N FAB_ITEMS:N EREC_ITEMS:N for parsing

Usage: python3 mto_merge_web.py --output out.xlsx file1.csv file2.xlsx ...
       python3 mto_merge_web.py --output out.xlsx --debug-others file1.csv ...
"""
import sys
import os
import re
import argparse
from collections import OrderedDict
from functools import lru_cache
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ===================================================================
# CONSTANTS
# ===================================================================
SUBSEC_ORDER = [
    "PIPE", "FITTINGS", "FLANGES", "GASKETS", "BOLTS",
    "VALVES / IN-LINE ITEMS", "SPECIALTY ITEMS", "INSTRUMENTS",
    "SUPPORTS", "OTHERS"
]
# O(1) sort-key lookup (much faster than SUBSEC_ORDER.index(x) in a tight loop)
_SUBSEC_IDX = {s: i for i, s in enumerate(SUBSEC_ORDER)}

EREC_SUBSECS = {
    "GASKETS", "BOLTS", "VALVES / IN-LINE ITEMS", "SPECIALTY ITEMS",
    "INSTRUMENTS", "SUPPORTS"
}

FAB_SUPPORT_KEYWORDS = [
    "SHOE", "DUMMY", "TRUNNION", "WEAR PAD", "WEAR PLATE",
    "LIFTING LUG", "LUG",
]

# Colors
C_HDR_BG  = "001F4E79"; C_HDR_FG  = "00FFFFFF"
C_LINE_BG = "00D9E1F2"; C_FAB_BG  = "002E75B6"
C_EREC_BG = "0070AD47"; C_SUB_BG  = "005B9BD5"
C_ALT_BG  = "00EBF3FB"; C_FOOT_FG = "00808080"
C_TITLE   = "001F4E79"
C_OTH_BG  = "00FF0000"  # red highlight for OTHERS (debug)

# ===================================================================
# CLASSIFICATION PATTERNS
# All patterns compiled once at module load for performance.
# ===================================================================

# --- INSTRUMENTS: valve/instrument tags ---
# Group 1: Unambiguous multi-char codes — safe to match anywhere
_RE_VALVE_TAG_LONG = re.compile(
    r'\b(SDV|EBV|MOV|AOV|SOV|ESV|ROV|HOV|POV|'
    r'PSV|PRV|TSV|SRV|ESDV|HIPPS|BDV|ZV|XCV|'
    r'PCV|LCV|FCV|TCV|HCV|'
    r'PDT|FIC|FIT|AIT|LIC|LIT|TIC|TIT|PIT|PIC|PdIT|PdI|'
    r'FCV|TCV)\b'
)
# Group 2: Short 2-letter codes — only match "TAG-NNN" (hyphen required) to avoid false positives.
# e.g. "FT-101", "PT-201A", "AT-301" → INSTRUMENTS
# but NOT "SET AT 100" (no hyphen), "FLAT CS", "LITER", "TI RE", etc.
_RE_VALVE_TAG_SHORT = re.compile(
    r'\b(PG|PT|FT|FE|AT|LT|LG|LI|TT|TI|PI|RV)\b'
    r'\-\w+'  # must have hyphen then alphanumeric suffix
)

# --- FITTINGS ---
_RE_TEE       = re.compile(r'\bTEE\b')
_RE_CAP_ST    = re.compile(r'^CAP[\s,;/]')
_RE_CAP_WORD  = re.compile(r'\bPIPE\s+CAP\b|\bCAP\s+END\b')
_RE_CROSS     = re.compile(r'\bCROSS\b(?!\s*SECTION)')
_RE_BEND      = re.compile(r'\bBEND\b(?!\s*RADIUS)')
_RE_ELBOW_OL  = re.compile(r'\b(ELBOW|SWEEPOLET|NIPOLET|LATROLET|'
                            r'THREADOLET|FLANGEOLET|COUPOLET|'
                            r'SOCKET-O-LET|WELD-O-LET)\b', re.IGNORECASE)

# --- BOLTS ---
_RE_ANCH_B = re.compile(r'\bANCHOR\s+BOLT')
_RE_U_BOLT = re.compile(r'\bU[-\s]?BOLT\b')
_RE_BOLT_KW = re.compile(
    r'\bSTUDBOLT[S]?\b|\bBOLT[S]?\b|\bSTUD[S]?\b|\bNUT[S]?\b|\bWASHER[S]?\b|'
    r'\bTHREADED\s+ROD\b|\bHEX\s*HEAD\b|\bHEXAGON[AL]*\s*BOLT\b|'
    r'\bMACHINE\s+BOLT\b|\bEYE\s+BOLT\b|\bHOOK\s+BOLT\b|'
    r'\bSET\s+SCREW\b|\bCAP\s+SCREW\b|\bLOCK\s+WASHER\b'
)
# Descriptions whose LEADING word is a bolt-material. We check this early
# so that rows like "STUD BOLT 2 NUTS, ..., WELDNECK FLANGE, ..." are
# classified as BOLTS (the bolt is the item; the flange is just the fixture
# it bolts onto). U-BOLT excluded here -> pipe support, handled elsewhere.
_RE_BOLT_HEAD = re.compile(
    r'^(STUDBOLT[S]?|STUD\s+BOLT[S]?|STUD[S]?\b(?!\s*END)|'
    r'BOLT[S]?\b|HEX\s*BOLT[S]?|HEXAGON[AL]*\s*BOLT[S]?|MACHINE\s+BOLT[S]?|'
    r'EYE\s+BOLT[S]?|HOOK\s+BOLT[S]?|ANCHOR\s+BOLT[S]?|'
    r'NUT[S]?\b|HEX\s*NUT[S]?|LOCK\s*NUT[S]?|'
    r'WASHER[S]?\b|LOCK\s+WASHER[S]?|'
    r'SCREW[S]?\b|CAP\s+SCREW[S]?|SET\s+SCREW[S]?|'
    r'THREADED\s+ROD[S]?|FASTENER[S]?)(?![A-Z])'
)

# --- SUPPORTS ---
_RE_SUP_ST = re.compile(
    r'^(SHOE|SUPPORT|DUMMY|TRUNNION|LUG|ANCHOR|SNUBBER|STRUT|SADDLE|CLAMP|'
    r'HANGER|BRACKET|TRAPEZE|CLEVIS|BEAM|ROD|SPRING|SWAY|RISER|VARIABLE|'
    r'CONSTANT|INSULATION|SLEEVE|CRADLE)[\s,;/]'
)
# Descriptions whose LEADING word is a support hardware (U-CLAMP, U-BOLT, CLAMP,
# SHOE, HANGER, ...). Must run BEFORE the generic "FLANGE in desc" check so
# rows like "U-CLAMP WELDNECK FLANGE, ..." are classified as SUPPORTS (the
# item IS the clamp; the flange is the fixture it clamps onto).
_RE_SUP_HEAD = re.compile(
    r'^(U[-\s]?CLAMP|U[-\s]?BOLT|U[-\s]?BRACKET|C[-\s]?CLAMP|'
    r'PIPE\s+(CLAMP|SHOE|SUPPORT|HANGER|GUIDE|ANCHOR|RACK)|'
    r'SHOE|SUPPORT|DUMMY|TRUNNION|LUG|SNUBBER|STRUT|SADDLE|'
    r'CLAMP|HANGER|BRACKET|TRAPEZE|CLEVIS|TURNBUCKLE|'
    r'SPRING\s+(CAN|HANGER|SUPPORT)|CONSTANT\s+HANGER|'
    r'VARIABLE\s+(HANGER|SPRING)|SWAY\s+BRACE|RISER\s+CLAMP|'
    r'BEAM\s+CLAMP|ROD\s+HANGER|CRADLE|WEAR\s+(PAD|PLATE)|'
    r'REINFORCING\s+PAD|REINFORCEMENT\s+PAD|RE[-\s]?PAD|REPAD|'
    r'[LUTCIHZ][-\s]+SHAPE|T[-\s]+POST|PORTAL|'
    r'STRUCTURAL\s+SUPPORT|STEEL\s+STRUCTURE|CHANNEL|ANGLE\s+BAR|'
    r'BASE\s+PLATE|GUSSET|STIFFENER|SINGLE\s+BRACKET|'
    r'SINGGLE\s+BRACKET|DOUBLE\s+BRACKET)\b'
)
_RE_SUP_WB = re.compile(
    r'\bSUPPORT\b|\bHANGER\b|\bSNUBBER\b|\bSTRUT\b|\bSADDLE\b|\bTRAPEZE\b|'
    r'\bSPRING\s+(CAN|SUPPORT|HANGER)\b|\bCONSTANT\s+HANGER\b|'
    r'\bVARIABLE\s+HANGER\b|\bSWAY\s+BRACE\b|\bRISER\s+CLAMP\b|'
    r'\bBEAM\s+CLAMP\b|\bROD\s+HANGER\b|\bPIPE\s+CLAMP\b|\bPIPE\s+RACK\b|'
    r'\bCRADLE\b|\bSLEEVE\b|\bCLEVIS\b|\bTURNBUCKLE\b|\bROLL(ER)?\b|'
    r'\bINSULATION\s+SUPPORT\b|\bINSULATION\s+RING\b|'
    # Structural support words (catch typos / various forms anywhere in desc)
    r'\bBRACKET[S]?\b|\bREINFORCING\s+PAD\b|\bREINFORCEMENT\s+PAD\b|'
    r'\bRE[-\s]?PAD\b|\bWEAR\s+(PAD|PLATE)\b|'
    r'\b[LUTCIHZ][-\s]+SHAPE\b|\bT[-\s]+POST\b|'
    r'\bSTRUCTURAL\s+SUPPORT\b|\bSTEEL\s+STRUCTURE\b|'
    r'\bGUSSET\s+PLATE\b|\bSTIFFENER\b|\bBASE\s+PLATE\b'
)
_RE_GUIDE  = re.compile(r'\bGUIDE\b|\bHOLD[\s\-]DOWN\b|\bLINE\s+STOP\b|\bSLIDE\b')
_RE_WEAR   = re.compile(r'\bWEAR\s+(PAD|PLATE|RING)\b|\bDEFLECTOR\b|\bBAFFLE\b')

# --- FLANGES ---
# Note: do NOT include ambiguous abbreviations like SW, WN, LJ, or THREADED here —
# these appear in fittings descriptions too. Only unambiguous full words.
_RE_FLANGE_TYPE = re.compile(
    r'\b(WELD\s*NECK|WELDNECK|SLIP[\s\-]ON|SLIP\s*ON|'
    r'LAP\s+JOINT|ORIFICE\s+FLANGE|'
    r'REDUCING\s+FLANGE|SPECTACLE\s+FLANGE|PADDLE\s+FLANGE)\b'
)
# Socket-weld flange: only match if FLANGE word is also present (handled by "FLANGE" in du check)

# --- GASKETS ---
_RE_GASKET = re.compile(
    r'\bGASKET[S]?\b|\bGKT[S]?\b|\bPACKING\b|\bRING\s+JOINT\b|\bSPIRAL\s+WOUND\b|'
    r'\bSHEET\s+GASKET\b|\bO[\s\-]RING\b|\bSEAL\s+RING\b|\bSEALING\s+RING\b|'
    r'\bGRAPHITE\s+(GASKET|PACKING|GKT)\b|\bKAMPROFILE\b|\bJACKETED\s+GASKET\b|'
    r'\bNON[\s\-]?METAL\s+(FLAT\s+)?GKT\b|\bFLAT\s+GKT\b'
)
# Desc whose LEADING word is a gasket/GKT. Must run before FLANGE check so
# "NON METAL FLAT GKT, ..., WELDNECK FLANGE, ..." -> GASKETS (not FLANGES).
_RE_GASKET_HEAD = re.compile(
    r'^(GASKET[S]?|GKT[S]?|NON[\s\-]?METAL\s+(FLAT\s+)?GKT|'
    r'FLAT\s+GKT|SPIRAL\s+WOUND|RING\s+JOINT|METAL\s+GASKET|'
    r'RTJ\s+GASKET|SHEET\s+GASKET|PTFE\s+GASKET|GRAPHITE\s+GASKET|'
    r'JACKETED\s+GASKET|KAMPROFILE)\b'
)

# ===================================================================
# KEYWORD LISTS
# ===================================================================

# Specialty inline items (piping accessories)
_SPECIALTY_KW = [
    # NOTE: Generic "STRAINER" removed — only temporary/cone strainers are specialty.
    # Y-STRAINER, BASKET STRAINER, DUPLEX STRAINER → VALVES / IN-LINE ITEMS.
    # "STRAINER" alone is in _VALVE_KW to catch all inline strainers.
    "STEAM TRAP", "EXPANSION JOINT", "FLEX JOINT",
    "BELLOWS", "SWIVEL JOINT", "RUPTURE DIS", "BURSTING DIS",
    "FLAME ARRESTER", "DETONATION ARRESTER",
    "SPECTACLE BLIND", "SPEC. BLIND", "PADDLE BLIND", "SPADE BLIND",
    "RING SPACER", "BLANKING DIS", "LINE BLIND",
    "PIG LAUNCHER", "PIG RECEIVER", "PIG TRAP", "PIGGING VALVE",
    "STATIC MIXER", "PULSATION DAMPENER", "SURGE SUPPRESSOR",
    "SIGHT GLASS", "SAMPLE COOLER", "SILENCER", "NOISE ATTENUATOR",
    "FLEXIBLE HOSE", "DESUPERHEATER", "EJECTOR",
    "VORTEX BREAKER", "VORTEX TUBE", "ANTI-VORTEX",
    "DIFFUSER", "SPRAY NOZZLE", "SPRAY RING",
    "FLOW CONDITIONER", "FLOW STRAIGHTENER",
    "MIXER", "EDUCTOR",
    "FILTER ELEMENT", "FILTER CARTRIDGE",
    "CHEMICAL INJECTION QUILL", "INJECTION QUILL",
    "SAND PROBE", "CORROSION COUPON",
    "BLOW DOWN VALVE", "BLOWDOWN VALVE",
    "SUBSEA",  # subsea specialty
]

# Instrument valve / actuated keywords
_INST_VALVE_KW = [
    "INSTRUMENT VALVE", "ACTUATED VALVE", "SHUTDOWN VALVE",
    "CONTROL VALVE", "BY / INST", "BY/INST",
    "PNEUMATIC ACTUATOR", "ELECTRIC ACTUATOR", "HYDRAULIC ACTUATOR",
]

# Instrument (measuring devices, transmitters, gauges, detectors)
_INSTRUMENT_KW = [
    "ORIFICE PLATE", "ORIFICE FLANGE", "FLOW ELEMENT", "FLOW NOZZLE",
    "VENTURI", "PITOT TUBE", "ANNUBAR",
    "PRESSURE GAUGE", "PRESSURE TRANSMITTER", "PRESSURE INDICATOR",
    "DIFFERENTIAL PRESSURE", "MANOMETER",
    "THERMOMETER", "THERMOWELL", "TEMPERATURE WELL", "RTD", "THERMOCOUPLE",
    "TEMPERATURE TRANSMITTER", "TEMPERATURE INDICATOR",
    "FLOW METER", "FLOW TRANSMITTER", "FLOW INDICATOR",
    "LEVEL GAUGE", "LEVEL TRANSMITTER", "LEVEL INDICATOR", "LEVEL GLASS",
    "GAUGE GLASS", "SIGHT FLOW", "SIGHT GLASS",
    "ANALYZER", "DETECTOR", "SENSOR",
    "TRANSMITTER", "INDICATOR", "RECORDER", "CONTROLLER",
    "GAUGE VALVE", "INSTRUMENT ROOT VALVE", "GAUGE ROOT",
    "INSTRUMENT ISOLATION VALVE", "BLEED VALVE", "VENT PLUG",  # instrument manifold items
    "INSTRUMENT MANIFOLD", "MANIFOLD VALVE",
    "SAMPLE POINT", "SAMPLE VALVE", "SAMPLE CONNECTION",
    "LIMIT SWITCH", "SOLENOID",
    "SPEED DETECTOR", "VIBRATION",
    "GAS DETECTOR", "FIRE DETECTOR", "SMOKE DETECTOR",
    # Instrument accessories / root valves
    "AIR CHAMBER", "AIR ACCUMULATOR", "AIR RECEIVER",
    "CONDENSATE POT", "SEAL POT", "IMPULSE LINE",
    "CORROSION PROBE", "CORROSION COUPON",
    "SAMPLING", "SAMPLE CYLINDER",
    # NOTE: "RELIEF VALVE" intentionally omitted — PSVs / SRVs go to VALVES / IN-LINE ITEMS
    # Only INSTRUMENT-tagged relief valves (PSV-xxx) are caught by _RE_VALVE_TAG above
]

# Valve types  
_VALVE_KW = [
    "VALVE", "RELIEF", "SAFETY RELIEF", "SAFETY VALVE",
    "GLOBE", "GATE", "BALL", "BUTTERFLY",
    "CHECK", "NEEDLE", "PLUG VALVE", "DIAPHRAGM",
    "CHOKE VALVE", "CHOKE", "THROTTLE",
    "PRESSURE REDUCING", "PRESSURE REGULATING", "BACK PRESSURE",
    "ANGLE VALVE", "ANGLE GLOBE", "ANGLE GATE",
    "KNIFE GATE", "KNIFE EDGE",
    "FLOAT VALVE", "FOOT VALVE", "FLUSH VALVE",
    "PINCH VALVE", "WAFER CHECK",
    "LOCKUP VALVE", "LOCK-UP",
    "DBB", "DOUBLE BLOCK AND BLEED", "DOUBLE BLOCK & BLEED",
    "LIFT CHECK", "SWING CHECK", "TILTING CHECK", "DUAL PLATE CHECK",
    "PISTON CHECK", "NOZZLE CHECK",
    "CONDUIT GATE", "WEDGE GATE", "PARALLEL SLIDE",
    "Y-TYPE", "Y TYPE", "Y-STRAINER", "BASKET STRAINER",
    "SELF-CONTAINED", "SELF CONTAINED", "PILOT OPERATED",
]

# Fittings keywords
_FITTING_KW = [
    "ELBOW", "REDUCER", "OLET", "SOCKOLET", "WELDOLET",
    "COUPLING", "HALF COUPLING", "FULL COUPLING",
    "UNION", "SWAGE", "NIPPLE", "PLUG",
    "STUB END", "STUB-END",
    "CONCENTRIC", "ECCENTRIC",
    "BOSS", "INSERT",
]

# Pipe keywords (supplementary to startswith PIPE)
_PIPE_KW = [
    "PIPE;SEAMLESS", "PIPE;ERW", "PIPE;WELDED", "PIPE;LSAW", "PIPE;SSAW",
    "PIPE;EFW", "PIPE;HFW", "PIPE;SAW",
    "CASING PIPE", "LINE PIPE", "PROCESS PIPE",
    "PILING PIPE", "SLEEVE PIPE", "SPOOL PIPE",
    "GRE PIPE", "GRP PIPE", "FRP PIPE",
    "HDPE PIPE", "CPVC PIPE", "PVC PIPE", "PP PIPE",
    "STAINLESS PIPE", "ALLOY PIPE", "DUPLEX PIPE",
    "TUBE", "TUBING",  # instrument/hydraulic tubing
]

# Support supplementary keywords
_SUPPORT_KW = [
    "PIPE SHOE", "PIPE SUPPORT", "PIPE CLAMP", "PIPE GUIDE", "PIPE RACK",
    "GUIDE FOR", "HOLD DOWN", "LINE STOP", "SPRING SUPPORT",
    "PROTECTION SHIELD", "T-POST", "PORTAL", "TRAPEZE", "CLEAT",
    "SADDLE", "DUMMY LEG", "UNISTRUT", "CHANNEL",
    "ANCHOR CHAIR", "ANCHOR BRACKET",
    "INSULATION CLAMP", "INSULATION SUPPORT", "INSULATION RING",
    "TRUNION", "TRUNNION", "WEAR PAD", "WEAR PLATE",
    "SHOCK ABSORBER", "VIBRATION ISOLATOR",
    "WELDED LUG", "BASE PLATE", "GUSSET PLATE",
    "WELDED ATTACHMENT", "STRUCTURAL ATTACHMENT",
    "CLEVIS BRACKET", "CLEVIS PIN",
    "TURNBUCKLE", "EYE NUT", "EYE ROD", "SWIVEL",
    "THREADED ROD HANGER",  # not bolts, it's support
    "BEAM ATTACHMENT", "FLOOR MOUNTED",
    "SPRING CAN", "VARIABLE SPRING", "CONSTANT SPRING",
    "SNUBBER", "HYDRAULIC SNUBBER", "SWAY BRACE",
    "C-TYPE CLAMP", "SLIDE PLATE", "SLIDE SUPPORT",
    "ROLLER SUPPORT", "SLIDING SUPPORT",
    "TIE ROD", "TENSION ROD",
]


# ===================================================================
# MAIN CLASSIFICATION FUNCTION
# ===================================================================
@lru_cache(maxsize=8192)
def subsec_from_desc(desc: str) -> str:
    """
    Classify a material description into a subsection.
    Rules are applied top-down with the most specific first.
    Returns the subsection string; returns 'OTHERS' only if no rule matches.
    Result is cached per-description (descriptions repeat heavily across lines).
    """
    du = desc.upper().strip()

    # ---- 1. SPECIALTY ITEMS (before valve/instrument checks) ----
    # Temporary/startup strainers are specialty; Y-STRAINER/BASKET STRAINER → VALVES below
    if re.match(r'^(CONE|CONICAL|TEMPORARY|START[\s-]?UP)\s+STRAINER', du):
        return "SPECIALTY ITEMS"
    if any(kw in du for kw in _SPECIALTY_KW):
        return "SPECIALTY ITEMS"

    # ---- 2. INSTRUMENTS ----
    # Instrument tags (P&ID tag codes)
    # Long/unambiguous codes: SDV, PSV, MOV, etc. — match anywhere
    if _RE_VALVE_TAG_LONG.search(du):
        if not any(kw in du for kw in ["SHOE", "CLAMP", "DUMMY", "TRUNNION", "LUG"]):
            return "INSTRUMENTS"
    # Short codes: PT, FT, AT, LT, etc. — only match in "TAG-NNN" format
    if _RE_VALVE_TAG_SHORT.search(du):
        if not any(kw in du for kw in ["SHOE", "CLAMP", "DUMMY", "TRUNNION", "LUG"]):
            return "INSTRUMENTS"
    # Explicit instrument valve keywords
    if any(kw in du for kw in _INST_VALVE_KW):
        return "INSTRUMENTS"
    # Measuring/sensing instruments
    if any(kw in du for kw in _INSTRUMENT_KW):
        # Disambiguate: "ORIFICE FLANGE" → FLANGES, not INSTRUMENTS
        if "ORIFICE FLANGE" in du:
            return "FLANGES"
        # "SIGHT GLASS" is specialty (inline item), already caught above
        return "INSTRUMENTS"

    # ---- 3. VALVES / IN-LINE ITEMS ----
    if any(kw in du for kw in _VALVE_KW):
        # Exclude support items that contain valve-like words
        if not any(kw in du for kw in ["VALVE SUPPORT", "VALVE BRACKET", "VALVE STAND"]):
            return "VALVES / IN-LINE ITEMS"

    # ---- 4. FITTINGS (early intercept for items that look like PIPE/FLANGES but are fittings) ----
    # PIPE CAP starts with PIPE but is a fitting
    if _RE_CAP_WORD.search(du):
        return "FITTINGS"
    # FLANGEOLET contains FLANGE but is a fitting
    if re.search(r'\bFLANGEOLET\b', du):
        return "FITTINGS"
    # ELBOW-O-LET and similar olet fittings (before olet check in section 8)
    if re.search(r'\b(ELBOWOLET|ELBOW-O-LET)\b', du):
        return "FITTINGS"
    # QUICK COUPLING / COUPLING at start -> FITTINGS. Runs before FLANGE check
    # so "QUICK COUPLING, FLANGE END, ..." -> FITTINGS (not FLANGES).
    # Here FLANGE END is the end type of the coupling, not the item itself.
    if re.match(r'^(QUICK\s+COUPLING|(HALF\s+|FULL\s+)?COUPLING|UNION)\b', du):
        return "FITTINGS"

    # ---- 4b. BUTTERFLY VALVE (abbreviated). "BUT LP WAF" / "BUT WAF" /
    # "BUTTERFLY" at start of description -> VALVES. Must run before FLANGE
    # check because valve descriptions often mention mating flanges.
    if re.match(r'^(BUT|BUTTERFLY)[,\s]+(VALVE|LP|LUG|WAF|WAFER|GEAR|LEVER|'
                r'HP|MP|DISC|CL|CLASS|EN|API|ASME|ANSI|MSS|150|300|600|900)\b', du):
        return "VALVES / IN-LINE ITEMS"

    # ---- 4c. Valve type at start of description without the word "VALVE" ----
    # e.g. "GATE FM END RP, MSS SP-80, ... UNION BONNET, ... HANDWHEEL"
    #      "BALL RB FE, ASME B16.34, ... LEVER OPERATED"
    # Such rows lack the literal word "VALVE" but are clearly valves - detected
    # by leading valve type + valve-specific spec markers (BONNET/WEDGE/TRIM/
    # LEVER/HANDWHEEL/spec standard/class).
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
            return "VALVES / IN-LINE ITEMS"

    # ---- 5. PIPE ----
    if du.startswith("PIPE") and not any(
        kw in du for kw in ["PIPE SHOE", "PIPE SUPPORT", "PIPE CLAMP",
                             "PIPE GUIDE", "PIPE RACK", "PIPE BRACKET",
                             "PIPE SLEEVE", "PIPE CRADLE"]
    ):
        return "PIPE"
    # PIPE when the leading modifier is a pipe-making method (seamless / ERW / ...)
    # e.g. "SEAMLESS, PIPE, ASME B36.10, ASTM A106 GR. B, ..." -> PIPE
    if re.match(r'^(SEAMLESS|SMLS|ERW|EFW|HFW|LSAW|SSAW|SAW|WELDED|DRAWN|'
                r'CENTRIFUGAL|CAST|FORGED)[,\s]+PIPE\b', du):
        return "PIPE"
    if any(kw in du for kw in _PIPE_KW):
        return "PIPE"

    # ---- 5b. BOLTS (priority): description that STARTS with a bolt-material.
    # Must run before the generic "FLANGE in du" check because fastener rows
    # often reference the mating flange in the description tail, e.g.
    # "STUD BOLT 2 NUTS, ..., WELDNECK FLANGE, ..." is a BOLT item.
    # Excludes U-BOLT (support) which is checked in the SUPPORTS priority below.
    # Also accepts an optional "PIPE (GUIDE|CLAMP|SHOE|SUPPORT|HANGER|ANCHOR)"
    # prefix (item is bolt set for that support): e.g. "PIPE GUIDE STUD BOLT
    # 2 NUTS, ASME B1.1, A193 GR. B7 / A194 GR. 2H, ..."
    _desc_for_bolt = re.sub(
        r'^PIPE\s+(GUIDE|CLAMP|SHOE|SUPPORT|HANGER|ANCHOR|RACK)\s+', '', du
    )
    if _RE_BOLT_HEAD.match(_desc_for_bolt) and not _RE_U_BOLT.search(du):
        return "BOLTS"

    # ---- 5c. SUPPORTS (priority): description starting with a clamp/support
    # word. Runs AFTER BOLT priority (so ANCHOR BOLT -> BOLTS) but BEFORE
    # FLANGE check (so "U-CLAMP WELDNECK FLANGE" -> SUPPORTS, not FLANGES).
    if _RE_SUP_HEAD.match(du):
        return "SUPPORTS"

    # ---- 5d. GASKETS (priority): desc starting with a GKT/gasket word.
    # Must run before FLANGE check so "NON METAL FLAT GKT, ..., WELDNECK
    # FLANGE, ..." -> GASKETS (the flange is a mating reference).
    if _RE_GASKET_HEAD.match(du):
        return "GASKETS"

    # ---- 6. FLANGES ----
    if "FLANGE" in du:
        return "FLANGES"
    if _RE_FLANGE_TYPE.search(du):
        return "FLANGES"

    # ---- 7. GASKETS ----
    if _RE_GASKET.search(du):
        return "GASKETS"

    # ---- 8. BOLTS ----
    # Check SUPPORTS first for ambiguous items like "HANGER ROD, THREADED" or "TIE ROD"
    if re.search(r'\bHANGER\s+ROD\b|\bTIE\s+ROD\b|\bROD\s+HANGER\b', du):
        return "SUPPORTS"
    # U-BOLT is a pipe support, not a bolt fastener — must check BEFORE \bBOLT\b
    if _RE_U_BOLT.search(du):
        return "SUPPORTS"
    # Check FITTINGS for ambiguous items: PLUG (fitting) vs BOLT keywords
    # "PLUG, HEX HEAD" is a pipe fitting, not a bolt — check PLUG at start before bolt match
    if re.search(r'^PLUG[\s,;/]', du):
        return "FITTINGS"
    if _RE_ANCH_B.search(du):
        return "BOLTS"
    if _RE_BOLT_KW.search(du):
        return "BOLTS"

    # ---- 9. FITTINGS ----
    if any(kw in du for kw in _FITTING_KW):
        return "FITTINGS"
    if _RE_TEE.search(du):
        return "FITTINGS"
    if _RE_CAP_ST.search(du):
        return "FITTINGS"
    if _RE_CROSS.search(du):
        return "FITTINGS"
    if _RE_BEND.search(du):
        return "FITTINGS"
    if _RE_ELBOW_OL.search(du):
        return "FITTINGS"

    # ---- 10. SUPPORTS ----
    if _RE_SUP_ST.search(du):
        return "SUPPORTS"
    if any(kw in du for kw in _SUPPORT_KW):
        return "SUPPORTS"
    if _RE_SUP_WB.search(du) or _RE_GUIDE.search(du):
        return "SUPPORTS"
    if _RE_WEAR.search(du):
        return "SUPPORTS"

    # ---- 11. HEURISTIC FALLBACK ----
    # If description contains a nominal size pattern (e.g. "2\"", "50MM", "DN50", "NPS 2")
    # it is very likely a piping material that we missed — classify as FITTINGS
    # (conservative: better to be in FITTINGS than OTHERS)
    _size_hint = re.search(r'\b(DN|NPS|NB)\s*\d+|\d+[\s\"\']\s*(X|x)\s*\d+|'
                           r'\d+\s*(MM|INCH|IN\b|\")', du)
    if _size_hint:
        # Could be a fitting, pipe, or flange we don't recognise keyword-wise
        # Last chance: check for any common piping root words
        _pipe_roots = re.search(
            r'\b(SPOOL|PIECE|COMPONENT|ASSEMBLY|SECTION|PREFAB|FIELD|SHOP)\b', du
        )
        if _pipe_roots:
            return "FITTINGS"
        # Generic piping material with size → likely fitting
        return "FITTINGS"

    # ---- 11. OTHERS (truly unclassifiable) ----
    return "OTHERS"


def _is_erec_item(subsec: str, desc: str) -> bool:
    """Return True if item belongs to ERECTION MATERIALS."""
    if subsec not in EREC_SUBSECS:
        return False
    if subsec == "SUPPORTS":
        du = desc.upper()
        if any(k in du for k in FAB_SUPPORT_KEYWORDS):
            return False
    return True


# ===================================================================
# STYLE HELPERS (cached: build each unique style object only once,
# reuse the SAME instance across cells so openpyxl's style-dedupe
# fast-paths via identity instead of deep __eq__ / __hash__ walks)
# ===================================================================
_SIDE_THIN = Side(style="thin", color="00BFBFBF")
_BDR_THIN  = Border(left=_SIDE_THIN, right=_SIDE_THIN,
                    top=_SIDE_THIN, bottom=_SIDE_THIN)


@lru_cache(maxsize=256)
def _font(bold, sz, fc):
    return Font(name="Arial", bold=bold, size=sz, color=fc or "00000000")


@lru_cache(maxsize=64)
def _fill(bg):
    return PatternFill("solid", start_color=bg)


@lru_cache(maxsize=128)
def _align(h, wrap, indent):
    return Alignment(horizontal=h, vertical="center", wrap_text=wrap, indent=indent)


def _bdr():
    return _BDR_THIN


def _st(cell, bold=False, sz=9, fc=None, bg=None, h="left", wrap=False, indent=0):
    cell.font = _font(bold, sz, fc)
    if bg and bg != "00000000":
        cell.fill = _fill(bg)
    cell.alignment = _align(h, wrap, indent)
    cell.border = _BDR_THIN


def _sec_hdr(ws, row, label, bg, nc=7):
    ws.merge_cells(f"A{row}:{chr(64+nc)}{row}")
    c = ws.cell(row=row, column=1, value=label)
    _st(c, bold=True, sz=10, fc=C_HDR_FG, bg=bg, h="center")
    ws.row_dimensions[row].height = 16
    return row + 1


def _sub_hdr(ws, row, label, nc=7):
    ws.merge_cells(f"A{row}:{chr(64+nc)}{row}")
    c = ws.cell(row=row, column=1, value=label)
    _st(c, bold=True, sz=9, fc=C_HDR_FG, bg=C_SUB_BG, h="left", indent=1)
    ws.row_dimensions[row].height = 14
    return row + 1


# ===================================================================
# PARSE QTY
# ===================================================================
_RE_QTY = re.compile(r"[0-9]+\.?[0-9]*")

def parse_qty(s: str) -> float:
    m = _RE_QTY.search(str(s))
    return float(m.group()) if m else 0.0


def fmt_qty(val: float) -> str:
    if val == int(val):
        return str(int(val))
    return f"{val:.3f}".rstrip("0").rstrip(".")


# ===================================================================
# FILE READERS
# ===================================================================
def _read_xlsx(filepath: str) -> list:
    items = []
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        print(f"  [WARN] Cannot read {filepath}: {e}", file=sys.stderr)
        return items

    ws = wb.active
    line_no = "UNKNOWN"
    current_sec = ""
    current_subsec = ""

    for row in ws.iter_rows(values_only=True):
        if not any(v for v in row):
            continue
        a = str(row[0]).strip() if row[0] else ""
        b = str(row[1]).strip() if row[1] else ""

        # Detect LINE NUMBER header
        if "LINE NUMBER" in a.upper():
            line_no = re.sub(r"LINE NUMBER\s*:?\s*", "", a, flags=re.IGNORECASE).strip()
            continue

        # Detect section headers
        if a.upper() in ("FABRICATION MATERIALS", "ERECTION MATERIALS"):
            current_sec = a.upper()
            continue

        # Detect subsection headers (must be standalone, no value in col B)
        norm = a.upper().strip()
        if norm in SUBSEC_ORDER and not b:
            current_subsec = norm
            continue

        # Data row: col A = PT No (int), col B = description
        if b and a:
            try:
                int(a)
                desc = b
                size = str(row[2]).strip() if row[2] else ""
                qty = str(row[3]).strip() if len(row) > 3 and row[3] else ""
                unit = str(row[4]).strip() if len(row) > 4 and row[4] else ""
                if not unit:
                    unit = "EA"
                sub = current_subsec if current_subsec else subsec_from_desc(desc)
                is_erec = "ERECTION" in current_sec or _is_erec_item(sub, desc)
                sec = "ERECTION MATERIALS" if is_erec else "FABRICATION MATERIALS"
                items.append({
                    "line": line_no, "pt": a, "desc": desc,
                    "size": size, "qty_raw": qty, "unit": unit,
                    "section": sec, "subsec": sub,
                    "source": os.path.basename(filepath),
                })
            except (ValueError, IndexError):
                pass
    return items


def _read_csv(filepath: str) -> list:
    import csv
    items = []
    try:
        with open(filepath, "r", encoding="utf-8-sig", errors="replace") as f:
            reader = csv.DictReader(f)
            for row in reader:
                desc = row.get("COMPONENT DESCRIPTION", "").strip()
                unit = row.get("UNIT", "").strip() or "EA"
                subsec_raw = row.get("SUB-SECTION", "").strip()
                sub = subsec_raw if subsec_raw in SUBSEC_ORDER else subsec_from_desc(desc)
                sec = row.get("SECTION", "").strip()
                if not sec:
                    is_erec = _is_erec_item(sub, desc)
                    sec = "ERECTION MATERIALS" if is_erec else "FABRICATION MATERIALS"
                items.append({
                    "line":    row.get("LINE NUMBER", "").strip(),
                    "pt":      row.get("PT NO", "").strip(),
                    "desc":    desc,
                    "size":    row.get("NOM. SIZE (MM/INCH)", "").strip(),
                    "qty_raw": row.get("QTY", "").strip(),
                    "unit":    unit,
                    "section": sec,
                    "subsec":  sub,
                    "source":  os.path.basename(filepath),
                })
    except Exception as e:
        print(f"  [WARN] Cannot read {filepath}: {e}", file=sys.stderr)
    return items


def read_file(filepath: str) -> list:
    ext = os.path.splitext(filepath)[1].lower()
    if ext in (".xlsx", ".xls", ".xlsm"):
        return _read_xlsx(filepath)
    else:
        return _read_csv(filepath)


# ===================================================================
# MERGE
# ===================================================================
def _desc_merge_key(desc: str) -> str:
    """FIX 2025: bo TAT CA separator (whitespace,',./-:') -> merge khong nhay cam typo separator.
    Vd: 'S-20, 150 LBS' va 'S-20 150 LBS' merge ok."""
    d = desc.upper()
    d = re.sub(r',?\s*\bID\s*NO\.?:?\s*\S+', '', d, flags=re.I)
    d = re.sub(r'[\s,\-/:.]+', '', d)
    return d.strip()

def merge_items(all_items: list) -> list:
    """Merge items with same (desc_norm, size, unit, section, subsec) -> sum QTY.
    FIX 2025: chuan hoa typo trong desc -> merge dung."""
    merged: dict = OrderedDict()
    for item in all_items:
        key = (_desc_merge_key(item["desc"]), item["size"], item["unit"], item["section"], item["subsec"])
        if key not in merged:
            merged[key] = {
                "desc": item["desc"], "size": item["size"],
                "unit": item["unit"], "section": item["section"],
                "subsec": item["subsec"], "qty": 0.0,
                "lines": [],
            }
        merged[key]["qty"] += parse_qty(item["qty_raw"])
        if item["line"] and item["line"] not in merged[key]["lines"]:
            merged[key]["lines"].append(item["line"])
    return list(merged.values())


# ===================================================================
# WRITE EXCEL
# ===================================================================
def _write_summary(wb, merged: list, source_files: list):
    ws = wb.create_sheet("SUMMARY", 0)
    for col, w in zip("ABCDEFG", [7, 62, 16, 10, 8, 22, 32]):
        ws.column_dimensions[col].width = w

    row = 1
    ws.merge_cells(f"A{row}:G{row}")
    c = ws.cell(row=row, column=1, value="MATERIAL TAKE-OFF - TONG HOP (SUMMARY)")
    _st(c, bold=True, sz=13, fc=C_TITLE, h="center")
    ws.row_dimensions[row].height = 24
    row += 1

    names = ", ".join(os.path.splitext(os.path.basename(f))[0] for f in source_files)
    src_txt = f"Tong hop tu {len(source_files)} file: {names}"
    ws.merge_cells(f"A{row}:G{row}")
    c = ws.cell(row=row, column=1, value=src_txt)
    _st(c, sz=9, bg=C_LINE_BG, h="left", wrap=True)
    ws.row_dimensions[row].height = max(16, min(-(-len(src_txt) // 80) * 14, 80))
    row += 1

    for j, (h, a) in enumerate(zip(
        ["NO.", "COMPONENT DESCRIPTION", "NOM. SIZE (MM/INCH)", "QTY", "UNIT", "SECTION", "LINE NUMBERS"],
        ["center"] * 7,
    ), 1):
        c = ws.cell(row=row, column=j, value=h)
        _st(c, bold=True, sz=10, fc=C_HDR_FG, bg=C_HDR_BG, h=a, wrap=True)
    ws.row_dimensions[row].height = 30
    row += 1

    fab  = [i for i in merged if "ERECTION" not in i["section"].upper()]
    erec = [i for i in merged if "ERECTION" in i["section"].upper()]

    def write_group(items, label, bg):
        nonlocal row
        if not items:
            return
        row = _sec_hdr(ws, row, label, bg)
        cur_sub = None
        alt = False
        no = 1
        for item in sorted(items, key=lambda i: _SUBSEC_IDX.get(i["subsec"], 99)):
            if item["subsec"] != cur_sub:
                row = _sub_hdr(ws, row, item["subsec"])
                cur_sub = item["subsec"]
                alt = False
            bg2 = C_ALT_BG if alt else None
            lines_str = " | ".join(item["lines"])
            sec_short = "FABRICATION" if "FABRICATION" in label else "ERECTION"
            ws.row_dimensions[row].height = max(14, min(-(-len(item["desc"]) // 62) * 14, 80))
            for j, (v, a) in enumerate(zip(
                [str(no), item["desc"], item["size"], fmt_qty(item["qty"]),
                 item["unit"], sec_short, lines_str],
                ["center", "left", "center", "center", "center", "center", "left"],
            ), 1):
                c = ws.cell(row=row, column=j, value=v)
                # Highlight OTHERS items in red for easy identification
                cell_bg = C_OTH_BG if item["subsec"] == "OTHERS" else bg2
                _st(c, sz=9, bg=cell_bg, h=a, wrap=True)
            row += 1
            no += 1
            alt = not alt

    write_group(fab,  "FABRICATION MATERIALS", C_FAB_BG)
    write_group(erec, "ERECTION MATERIALS",    C_EREC_BG)

    ws.row_dimensions[row].height = 6
    row += 1
    ws.merge_cells(f"A{row}:G{row}")
    c = ws.cell(row=row, column=1,
                value=f"Tong cong: {len(merged)} loai vat lieu | Auto-generated by mto_merge_web.py")
    c.font = Font(name="Arial", size=8, italic=True, color=C_FOOT_FG)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.freeze_panes = "A4"


def _write_line_sheet(wb, items: list, line_no: str):
    """Write a per-line-number sheet."""
    name = re.sub(r'[\\/:*?\[\]]', "-", line_no)[:31] or "Unknown"
    ws = wb.create_sheet(name)
    for col, w in zip("ABCDEF", [7, 62, 16, 10, 8, 22]):
        ws.column_dimensions[col].width = w

    row = 1
    ws.merge_cells(f"A{row}:F{row}")
    c = ws.cell(row=row, column=1, value="MATERIAL TAKE-OFF (MTO)")
    _st(c, bold=True, sz=13, fc=C_TITLE, h="center")
    ws.row_dimensions[row].height = 24
    row += 1

    ws.merge_cells(f"A{row}:F{row}")
    c = ws.cell(row=row, column=1, value=f"LINE NUMBER:  {line_no}")
    _st(c, bold=True, sz=10, bg=C_LINE_BG, h="left")
    ws.row_dimensions[row].height = 16
    row += 1

    for j, (h, a) in enumerate(zip(
        ["PT NO", "COMPONENT DESCRIPTION", "NOM. SIZE (MM/INCH)", "QTY", "UNIT", "SECTION"],
        ["center"] * 6,
    ), 1):
        c = ws.cell(row=row, column=j, value=h)
        _st(c, bold=True, sz=10, fc=C_HDR_FG, bg=C_HDR_BG, h=a, wrap=True)
    ws.row_dimensions[row].height = 30
    row += 1

    fab  = [i for i in items if "ERECTION" not in i["section"].upper()]
    erec = [i for i in items if "ERECTION" in i["section"].upper()]

    def write_group(grp, label, bg):
        nonlocal row
        if not grp:
            return
        row = _sec_hdr(ws, row, label, bg, nc=6)
        cur_sub = None
        alt = False
        pt = 1
        for item in grp:
            if item["subsec"] != cur_sub:
                row = _sub_hdr(ws, row, item["subsec"], nc=6)
                cur_sub = item["subsec"]
                alt = False
            bg2 = C_ALT_BG if alt else None
            sec_short = "FABRICATION" if "FABRICATION" in label else "ERECTION"
            ws.row_dimensions[row].height = max(14, min(-(-len(item["desc"]) // 62) * 14, 80))
            for j, (v, a) in enumerate(zip(
                [str(pt), item["desc"], item["size"],
                 fmt_qty(item["qty"]), item["unit"], sec_short],
                ["center", "left", "center", "center", "center", "center"],
            ), 1):
                c = ws.cell(row=row, column=j, value=v)
                cell_bg = C_OTH_BG if item["subsec"] == "OTHERS" else bg2
                _st(c, sz=9, bg=cell_bg, h=a, wrap=True)
            row += 1
            pt += 1
            alt = not alt

    write_group(fab,  "FABRICATION MATERIALS", C_FAB_BG)
    write_group(erec, "ERECTION MATERIALS",    C_EREC_BG)

    ws.row_dimensions[row].height = 6
    row += 1
    ws.merge_cells(f"A{row}:F{row}")
    c = ws.cell(row=row, column=1, value=f"Auto-generated by mto_merge_web.py | Line: {line_no}")
    c.font = Font(name="Arial", size=8, italic=True, color=C_FOOT_FG)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.freeze_panes = "A4"


def _write_others_debug_sheet(wb, others: list):
    """Write a DEBUG sheet listing all OTHERS items for review."""
    ws = wb.create_sheet("OTHERS_DEBUG")
    for col, w in zip("ABCDE", [50, 20, 10, 8, 25]):
        ws.column_dimensions[col].width = w

    row = 1
    ws.merge_cells("A1:E1")
    c = ws.cell(row=1, column=1, value="UNCLASSIFIED ITEMS (OTHERS) - REVIEW REQUIRED")
    _st(c, bold=True, sz=11, fc="00FFFFFF", bg=C_OTH_BG, h="center")
    ws.row_dimensions[1].height = 18
    row += 1

    for j, h in enumerate(["DESCRIPTION", "SIZE", "QTY", "UNIT", "SOURCE FILE"], 1):
        c = ws.cell(row=row, column=j, value=h)
        _st(c, bold=True, sz=10, fc=C_HDR_FG, bg=C_HDR_BG, h="center")
    ws.row_dimensions[row].height = 20
    row += 1

    alt = False
    for item in others:
        bg2 = "00FFE0E0" if alt else "00FFF5F5"
        for j, (v, a) in enumerate(zip(
            [item.get("desc",""), item.get("size",""),
             item.get("qty_raw",""), item.get("unit",""), item.get("source","")],
            ["left","center","center","center","left"],
        ), 1):
            c = ws.cell(row=row, column=j, value=v)
            _st(c, sz=9, bg=bg2, h=a, wrap=True)
        row += 1
        alt = not alt

    ws.merge_cells(f"A{row}:E{row}")
    c = ws.cell(row=row, column=1,
                value=f"Total unclassified: {len(others)} items. "
                      f"Add missing keywords to subsec_from_desc() to fix.")
    c.font = Font(name="Arial", size=8, italic=True, color=C_FOOT_FG)
    ws.row_dimensions[row].height = 14


# ===================================================================
# MAIN
# ===================================================================
# ============================================================
# FIX 2025: Self-validation + Hybrid source detection
# ============================================================
_PY_FOOTER_MARKERS = ("Auto-generated by mto_from_dwg.py",
                      "Auto-generated by mto_from_dxf.py",
                      "Auto-generated by mto_merge.py",
                      "Auto-generated by mto_merge_web.py")

def _detect_source(filepath):
    if not filepath.lower().endswith('.xlsx'):
        return 'CSV/legacy'
    try:
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        for r in range(max(1, ws.max_row - 30), ws.max_row + 1):
            for c in range(1, min(ws.max_column, 4) + 1):
                v = ws.cell(r, c).value
                if v and any(m in str(v) for m in _PY_FOOTER_MARKERS):
                    wb.close(); return 'Python'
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


def main():
    parser = argparse.ArgumentParser(description="MTO Merger (web version)")
    parser.add_argument("files", nargs="+", help="Input CSV/Excel files")
    parser.add_argument("--output", "-o", required=True, help="Output Excel file path")
    parser.add_argument("--debug-others", action="store_true",
                        help="Add an OTHERS_DEBUG sheet listing unclassified items")
    parser.add_argument("--per-line", action="store_true",
                        help="Also write one sheet per LINE NUMBER (default: SUMMARY only). "
                             "Per-line sheets can dominate runtime on large projects.")
    args = parser.parse_args()

    all_items = []
    hybrid_stats = []
    file_per_item = []
    for filepath in args.files:
        if not os.path.exists(filepath):
            print(f"  [WARN] File not found: {filepath}", file=sys.stderr)
            continue
        items = read_file(filepath)
        src = _detect_source(filepath)
        print(f"  Read {len(items)} items from {os.path.basename(filepath)} [{src}]",
              file=sys.stderr)
        all_items.extend(items)
        hybrid_stats.append({'file': os.path.basename(filepath), 'source': src,
                             'num_items': len(items), 'note': ''})
        for _ in items:
            file_per_item.append(os.path.basename(filepath))

    if not all_items:
        print("[ERR] No items found in any input file.", file=sys.stderr)
        sys.exit(1)

    merged = merge_items(all_items)

    fab_items  = [i for i in merged if "ERECTION" not in i["section"].upper()]
    erec_items = [i for i in merged if "ERECTION" in i["section"].upper()]
    other_raw  = [i for i in all_items if i["subsec"] == "OTHERS"]

    if other_raw:
        print(f"  [WARN] {len(other_raw)} item(s) classified as OTHERS:", file=sys.stderr)
        seen = set()
        for it in other_raw:
            k = it["desc"]
            if k not in seen:
                print(f"         OTHERS: '{it['desc']}' | size={it['size']} | src={it['source']}",
                      file=sys.stderr)
                seen.add(k)

    # Build workbook
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    _write_summary(wb, merged, args.files)

    # Per-line sheets (from raw items, not merged).
    # Disabled by default because one-sheet-per-line-number dominates runtime
    # on large projects. Pass --per-line to re-enable.
    if args.per_line:
        lines_seen = []
        line_items_map: dict = {}
        for item in all_items:
            ln = item["line"]
            if ln not in line_items_map:
                line_items_map[ln] = []
                lines_seen.append(ln)
            line_items_map[ln].append(item)

        for ln in lines_seen:
            line_merged = merge_items(line_items_map[ln])
            _write_line_sheet(wb, line_merged, ln)

    # Optional debug sheet for OTHERS
    if args.debug_others and other_raw:
        _write_others_debug_sheet(wb, other_raw)

    # Save
    os.makedirs(os.path.dirname(args.output), exist_ok=True) if os.path.dirname(args.output) else None
    wb.save(args.output)

    # Audit: validate moi item -> AUDIT_HYBRID + AUDIT_WARN
    no_validate = os.environ.get('MTO_NO_VALIDATE', '').lower() in ('1','true','yes')
    if not no_validate:
        warnings_list = []
        for it, fname in zip(all_items, file_per_item):
            ws_ = _validate_item(it)
            if ws_:
                warnings_list.append({'file': fname, 'desc': it.get('desc', ''),
                                      'size': it.get('size', ''),
                                      'qty': it.get('qty_raw', it.get('qty', '')),
                                      'subsec': it.get('subsec', ''), 'warns': ws_})
        _write_audit_sheets(args.output, hybrid_stats, warnings_list)
        print(f"AUDIT_WARN_COUNT:{len(warnings_list)}")

    # Print stats for parsing by the web server
    total = len(merged)
    fab   = len(fab_items)
    erec  = len(erec_items)
    oth   = len([i for i in merged if i["subsec"] == "OTHERS"])
    print(f"TOTAL_ITEMS:{total}")
    print(f"FAB_ITEMS:{fab}")
    print(f"EREC_ITEMS:{erec}")
    print(f"OTHER_ITEMS:{oth}")
    print(f"Saved: {args.output}", file=sys.stderr)


if __name__ == "__main__":
    main()
