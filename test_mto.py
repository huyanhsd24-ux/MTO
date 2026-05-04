#!/usr/bin/env python3
"""
Regression test cho mto_from_dxf.py.

Chay:  python3 scripts/mto/test_mto.py
       -> PASS neu tat ca kiem tra deu dung, exit 0
       -> FAIL neu co loi, in chi tiet va exit 1

Them file DXF moi: them vao CASES, chay 1 lan voi verbose=True de lay
expected counts, sau do dat cung vao CASES.

Luu y: Script can co DXF nam trong attached_assets/ (hoac chinh lai BASE_DIR).
"""

import subprocess, sys, os, tempfile, shutil, openpyxl, re
sys.path.insert(0, os.path.dirname(__file__))
import mto_from_dxf as _m

BASE_DIR = os.path.join(os.path.dirname(__file__), "..", "..", "attached_assets")
SCRIPT   = os.path.join(os.path.dirname(__file__), "mto_from_dxf.py")
PYTHON   = sys.executable

# ---------------------------------------------------------------------------
# Gia tri ky vong cho tung sheet doc lap.
#   key     : nhan dinh danh (chi de hien thi khi fail)
#   dxf     : ten file DXF trong attached_assets/
#   total   : tong so PT rows trong sheet Excel output
#   fab     : so PT rows voi section == FABRICATION
#   erec    : so PT rows voi section == ERECTION
#   contains: cac chuoi phai xuat hien trong it nhat mot mo ta (desc) bat ky
# ---------------------------------------------------------------------------
CASES = [
    # ------ 4-PF-F1-1032 MZ ------
    dict(key="MZ_Sht_1",
         dxf="4-PF-F1-1032-2H1-MZ_Sht_1_1775179669388.dxf",
         total=13, fab=7, erec=6,
         contains=["PIPE SMLS BE","FLANGE WN","PIPE SHOE"]),

    dict(key="MZ_Sht_2",
         dxf="4-PF-F1-1032-2H1-MZ_Sht_2_1775179669388.dxf",
         total=12, fab=6, erec=6,
         # PT11 XV VALVE + PT12 GUIDE FOR SHOE phai co mat (truoc day bi mat)
         contains=["XV VALVE WITH ACTUATOR","GUIDE FOR SHOE","A106 GR.B"]),

    # ------ 4-PF-F1-1032 MZ-X ------
    dict(key="MZX_Sht_1",
         dxf="4-PF-F1-1032-2H1-MZ-X_Sht_1_1775179669389.dxf",
         total=11, fab=7, erec=4,
         contains=["PIPE SMLS BE","FLANGE WN"]),

    dict(key="MZX_Sht_2",
         dxf="4-PF-F1-1032-2H1-MZ-X_Sht_2_1775179669387.dxf",
         total=11, fab=5, erec=6,
         contains=["PIPE SMLS BE","FLANGE WN"]),

    dict(key="MZX_Sht_3",
         dxf="4-PF-F1-1032-2H1-MZ-X_Sht_3_1775179669387.dxf",
         total=11, fab=4, erec=7,
         contains=["PIPE SMLS BE","FLANGE WN"]),

    dict(key="MZX_Sht_4",
         dxf="4-PF-F1-1032-2H1-MZ-X_Sht_4_1775179669388.dxf",
         total=13, fab=7, erec=6,
         contains=["PIPE SMLS BE","FLANGE WN"]),

    # ------ 4-PF-F1-1034 ------
    dict(key="F1034_Sht_1",
         dxf="4-PF-F1-1034-2H1_Sht_1_1775179669388.dxf",
         total=8, fab=3, erec=5,
         # Continuation "A106 GR.B" phai duoc gan vao mo ta PIPE (truoc day bi mat)
         # XV VALVE phai co mat (truoc day bi mat do y_bot sai)
         contains=["A106 GR.B","XV VALVE WITH ACTUATOR","PUP PIECE"]),

    # ------ 1-WP-A6-2239 ------
    dict(key="WP_Sheet4",
         dxf="1-WP-A6-2239_Sheet4_RevASB_1775122476972.dxf",
         total=7, fab=4, erec=3,
         contains=["PIPE"]),

    dict(key="WP_Sheet5",
         dxf="1-WP-A6-2239_Sheet5_RevASB_1775122476972.dxf",
         total=7, fab=5, erec=2,
         contains=["PIPE"]),

    dict(key="WP_Sheet6",
         dxf="1-WP-A6-2239_Sheet6_RevASB_1775122476973.dxf",
         total=5, fab=4, erec=1,  # 1 valve (BALL VALVE ... VB-488) -> luon EREC
         contains=["PIPE"]),
]

# ---------------------------------------------------------------------------
# Gia tri ky vong cho merged output khi chay 7 file 4-PF-F1 cung nhau.
# ---------------------------------------------------------------------------
MERGE_CASE = dict(
    dxfs=[
        "4-PF-F1-1032-2H1-MZ_Sht_1_1775179669388.dxf",
        "4-PF-F1-1032-2H1-MZ_Sht_2_1775179669388.dxf",
        "4-PF-F1-1032-2H1-MZ-X_Sht_1_1775179669389.dxf",
        "4-PF-F1-1032-2H1-MZ-X_Sht_2_1775179669387.dxf",
        "4-PF-F1-1032-2H1-MZ-X_Sht_3_1775179669387.dxf",
        "4-PF-F1-1032-2H1-MZ-X_Sht_4_1775179669388.dxf",
        "4-PF-F1-1034-2H1_Sht_1_1775179669388.dxf",
    ],
    fab=12, erec=24,
    # Sau khi merge, PIPE 4" phai gop thanh 1 dong (ko duoc co 2 dong PIPE BE 4")
    # va XV VALVE phai co mat dung 2 lan (2 tag: 2943A va 2943B)
    unique_pipe_4_fab=1,
    xv_valve_count=2,
)

# ---------------------------------------------------------------------------
def read_mto_excel(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(values_only=True):
        if row[0] and re.match(r'^\d+$', str(row[0]).strip()):
            rows.append({
                "pt":   str(row[0]).strip(),
                "desc": str(row[1] or ""),
                "sz":   str(row[2] or ""),
                "qty":  str(row[3] or ""),
                "unit": str(row[4] or ""),
                "sec":  str(row[5] or ""),
            })
    return rows


def run_single(dxf_name, tmpdir):
    """Chay script voi 1 DXF, tra ve (rows, excel_path)."""
    src = os.path.join(BASE_DIR, dxf_name)
    if not os.path.exists(src):
        raise FileNotFoundError(f"DXF khong tim thay: {src}")
    dst = os.path.join(tmpdir, dxf_name)
    shutil.copy(src, dst)
    result = subprocess.run(
        [PYTHON, SCRIPT, dst],
        capture_output=True, text=True, cwd=tmpdir
    )
    if result.returncode != 0:
        raise RuntimeError(f"Script loi:\n{result.stderr}")
    stem = os.path.splitext(dxf_name)[0]
    xlsx = os.path.join(tmpdir, stem + "_MTO.xlsx")
    if not os.path.exists(xlsx):
        raise FileNotFoundError(f"Excel output khong tim thay: {xlsx}")
    return read_mto_excel(xlsx), xlsx


def run_multi(dxf_names, tmpdir):
    """Chay script voi nhieu DXF, tra ve rows cua MTO_TONG_HOP.xlsx."""
    srcs = []
    for dxf_name in dxf_names:
        src = os.path.join(BASE_DIR, dxf_name)
        if not os.path.exists(src):
            raise FileNotFoundError(f"DXF khong tim thay: {src}")
        dst = os.path.join(tmpdir, dxf_name)
        shutil.copy(src, dst)
        srcs.append(dst)
    result = subprocess.run(
        [PYTHON, SCRIPT] + srcs,
        capture_output=True, text=True, cwd=tmpdir
    )
    if result.returncode != 0:
        raise RuntimeError(f"Script loi:\n{result.stderr}")
    merged = os.path.join(tmpdir, "MTO_TONG_HOP.xlsx")
    if not os.path.exists(merged):
        raise FileNotFoundError(f"Merged Excel khong tim thay: {merged}")
    return read_mto_excel(merged)


# ---------------------------------------------------------------------------
# Unit tests cho subsec_from_desc (khong can file DXF)
# ---------------------------------------------------------------------------
_SUBSEC_CASES = [
    # --- SPECIALTY ITEMS ---
    ("CONE STRAINER #2500 RTJ",               "SPECIALTY ITEMS"),
    ("TEMPORARY STRAINER 6\" 150#",           "SPECIALTY ITEMS"),
    ("STEAM TRAP 300# BW",                    "SPECIALTY ITEMS"),
    ("EXPANSION JOINT 150# RF",               "SPECIALTY ITEMS"),
    ("FLEX JOINT DN200",                      "SPECIALTY ITEMS"),
    ("BELLOWS EXPANSION 6\"",                 "SPECIALTY ITEMS"),
    ("SWIVEL JOINT 2\" 150#",                 "SPECIALTY ITEMS"),
    ("RUPTURE DISC 300# RF",                  "SPECIALTY ITEMS"),
    ("RUPTURE DISK 150# RF",                  "SPECIALTY ITEMS"),
    ("BURSTING DISC 300#",                    "SPECIALTY ITEMS"),
    ("FLAME ARRESTER 300# BW",                "SPECIALTY ITEMS"),
    ("DETONATION ARRESTER 6\"",               "SPECIALTY ITEMS"),
    ("SPECTACLE BLIND 300# RF",               "SPECIALTY ITEMS"),
    ("SPEC. BLIND 150# RF",                   "SPECIALTY ITEMS"),
    ("PADDLE BLIND 150# RF",                  "SPECIALTY ITEMS"),
    ("SPADE BLIND 300# RTJ",                  "SPECIALTY ITEMS"),
    ("RING SPACER 2500# RTJ",                 "SPECIALTY ITEMS"),
    ("BLANKING DISC 300#",                    "SPECIALTY ITEMS"),
    ("PIG LAUNCHER 10\" 300#",                "SPECIALTY ITEMS"),
    ("PIG RECEIVER 10\"",                     "SPECIALTY ITEMS"),
    ("PIG TRAP 8\"",                          "SPECIALTY ITEMS"),
    ("STATIC MIXER 6\" 150#",                 "SPECIALTY ITEMS"),
    ("PULSATION DAMPENER 4\" 300#",           "SPECIALTY ITEMS"),
    ("SURGE SUPPRESSOR 6\"",                  "SPECIALTY ITEMS"),
    ("SIGHT GLASS 2\" 150# RF",               "SPECIALTY ITEMS"),
    ("SAMPLE COOLER 3/4\"",                   "SPECIALTY ITEMS"),
    ("SILENCER 8\" 150#",                     "SPECIALTY ITEMS"),
    ("FLEXIBLE HOSE 2\" 150#",                "SPECIALTY ITEMS"),
    ("DESUPERHEATER 6\" 300#",                "SPECIALTY ITEMS"),
    ("EJECTOR 4\" 150#",                      "SPECIALTY ITEMS"),
    # --- INSTRUMENT VALVE (co chu "INSTRUMENT VALVE") -> INSTRUMENTS ---
    ("SHUTDOWN INSTRUMENT VALVE #2500 RTJ (VTA) SDV 2606A-3", "INSTRUMENTS"),
    ("INSTRUMENT VALVE 2\" 300# RF SDV-101",  "INSTRUMENTS"),
    ("ACTUATED VALVE 6\" 600# BW AOV-201",    "INSTRUMENTS"),
    # --- Valve tag abbreviations -> INSTRUMENTS ---
    ("SDV 2\" 2500# RTJ",                     "INSTRUMENTS"),
    ("MOV 4\" 600# BW",                       "INSTRUMENTS"),
    ("AOV 6\" 300# RF",                       "INSTRUMENTS"),
    ("SOV 1/2\" 150# SW",                     "INSTRUMENTS"),
    ("EBV 4\" 600# BW",                       "INSTRUMENTS"),
    ("ESV 6\" 900# BW",                       "INSTRUMENTS"),
    ("PSV 2\" 150# RF",                       "INSTRUMENTS"),
    ("PRV 3\" 300# RF",                       "INSTRUMENTS"),
    ("BDV 4\" 600# BW",                       "INSTRUMENTS"),
    ("ESDV 10\" 900# BW",                     "INSTRUMENTS"),
    ("HIPPS 6\" 2500# RTJ",                   "INSTRUMENTS"),
    # --- VALVES thuong ---
    ("GATE VALVE 600# RTJ",                   "VALVES / IN-LINE ITEMS"),
    ("BALL VALVE 300# RF",                    "VALVES / IN-LINE ITEMS"),
    ("CHECK VALVE 150# BW",                   "VALVES / IN-LINE ITEMS"),
    ("Y-STRAINER 600#",                       "VALVES / IN-LINE ITEMS"),
    ("BASKET STRAINER 150#",                  "VALVES / IN-LINE ITEMS"),
    ("DBB 2500# RTJ",                         "VALVES / IN-LINE ITEMS"),
    ("CONTROL VALVE 6\"",                     "VALVES / IN-LINE ITEMS"),
    ("SAFETY RELIEF VALVE 300#",              "VALVES / IN-LINE ITEMS"),
    # --- GASKETS ---
    ("SPIRAL WOUND GASKET 2500# RTJ",         "GASKETS"),
    ("RING JOINT GASKET 4\" RTJ",             "GASKETS"),
    ("SHEET GASKET 6\" 150# RF",              "GASKETS"),
    ("PACKING 2\" PTFE",                      "GASKETS"),
    # --- FLANGES ---
    ("WELD NECK FLANGE 600# RTJ",             "FLANGES"),
    ("SLIP-ON FLANGE 150# RF",                "FLANGES"),
    ("BLIND FLANGE 300# RF",                  "FLANGES"),
    # --- FITTINGS ---
    ("90 DEG ELBOW BW 300# 6\"",              "FITTINGS"),
    ("CONCENTRIC REDUCER BW 6\"X4\"",         "FITTINGS"),
    ("EQUAL TEE BW 4\"",                      "FITTINGS"),
    # --- BOLTS ---
    ("STUD BOLT WITH 2 HEX NUTS 2500#",       "BOLTS"),
    # --- PIPE ---
    ("PIPE SMLS BE SCH 80 A106B 4\"",         "PIPE"),
]


def test_subsec_classifications():
    """Kiem tra subsec_from_desc truc tiep, khong can DXF."""
    fails = []
    for desc, expected in _SUBSEC_CASES:
        got = _m.subsec_from_desc(desc)
        if got != expected:
            fails.append(f"  subsec('{desc}') = '{got}' (ky vong '{expected}')")
    return fails


# ---------------------------------------------------------------------------
def main():
    failures = []

    # ---- 0. Unit test subsec_from_desc ----
    print("=" * 60)
    print("UNIT TEST: subsec_from_desc")
    print("=" * 60)
    sub_fails = test_subsec_classifications()
    if sub_fails:
        for f in sub_fails:
            print(f"  FAIL {f}")
        failures.extend(sub_fails)
    else:
        print(f"  PASS subsec_from_desc: {len(_SUBSEC_CASES)} truong hop deu dung")
    print()

    # ---- 1. Kiem tra tung sheet rieng le ----
    print("=" * 60)
    print("KIEM TRA TUNG SHEET")
    print("=" * 60)
    for case in CASES:
        key = case["key"]
        tmpdir = tempfile.mkdtemp(prefix=f"mto_test_{key}_")
        try:
            rows, _ = run_single(case["dxf"], tmpdir)
        except Exception as e:
            failures.append(f"[{key}] Loi chay script: {e}")
            print(f"  FAIL {key}: {e}")
            shutil.rmtree(tmpdir, ignore_errors=True)
            continue

        total = len(rows)
        fab   = sum(1 for r in rows if r["sec"] == "FABRICATION")
        erec  = sum(1 for r in rows if r["sec"] == "ERECTION")
        all_descs = " | ".join(r["desc"] for r in rows)

        ok = True
        if total != case["total"]:
            msg = f"[{key}] total={total} (ky vong {case['total']})"
            failures.append(msg); print(f"  FAIL {msg}"); ok=False
        if fab != case["fab"]:
            msg = f"[{key}] FAB={fab} (ky vong {case['fab']})"
            failures.append(msg); print(f"  FAIL {msg}"); ok=False
        if erec != case["erec"]:
            msg = f"[{key}] EREC={erec} (ky vong {case['erec']})"
            failures.append(msg); print(f"  FAIL {msg}"); ok=False
        for needle in case.get("contains", []):
            if needle.upper() not in all_descs.upper():
                msg = f"[{key}] khong tim thay '{needle}' trong bat ky mo ta nao"
                failures.append(msg); print(f"  FAIL {msg}"); ok=False

        if ok:
            print(f"  PASS {key}: {total} items (FAB={fab} EREC={erec})")
        shutil.rmtree(tmpdir, ignore_errors=True)

    # ---- 2. Kiem tra merged output ----
    print()
    print("=" * 60)
    print("KIEM TRA MERGED OUTPUT (7 file 4-PF-F1)")
    print("=" * 60)
    tmpdir = tempfile.mkdtemp(prefix="mto_test_merge_")
    try:
        rows = run_multi(MERGE_CASE["dxfs"], tmpdir)
        fab  = sum(1 for r in rows if r["sec"] == "FABRICATION")
        erec = sum(1 for r in rows if r["sec"] == "ERECTION")

        mc = MERGE_CASE
        if fab != mc["fab"]:
            msg = f"[MERGE] FAB={fab} (ky vong {mc['fab']})"
            failures.append(msg); print(f"  FAIL {msg}")
        elif erec != mc["erec"]:
            msg = f"[MERGE] EREC={erec} (ky vong {mc['erec']})"
            failures.append(msg); print(f"  FAIL {msg}")
        else:
            # Kiem tra PIPE BE 4" chi co 1 dong FAB (khong bi tach)
            pipe_be_4 = [r for r in rows
                         if r["sec"]=="FABRICATION"
                         and "PIPE SMLS BE" in r["desc"].upper()
                         and r["sz"]=="4"]
            if len(pipe_be_4) != mc["unique_pipe_4_fab"]:
                msg = (f"[MERGE] PIPE SMLS BE sz=4 FAB: {len(pipe_be_4)} dong "
                       f"(ky vong {mc['unique_pipe_4_fab']} - phai gop lai thanh 1)")
                failures.append(msg); print(f"  FAIL {msg}")
            else:
                # Kiem tra XV VALVE xuat hien dung 2 lan trong EREC
                xv = [r for r in rows
                      if r["sec"]=="ERECTION"
                      and "XV VALVE WITH ACTUATOR" in r["desc"].upper()]
                if len(xv) != mc["xv_valve_count"]:
                    msg = (f"[MERGE] XV VALVE EREC: {len(xv)} lan "
                           f"(ky vong {mc['xv_valve_count']})")
                    failures.append(msg); print(f"  FAIL {msg}")
                else:
                    print(f"  PASS MERGE: FAB={fab} EREC={erec} | "
                          f"PIPE-4-merge=OK | XV-VALVE={len(xv)}")
    except Exception as e:
        failures.append(f"[MERGE] Loi: {e}")
        print(f"  FAIL [MERGE]: {e}")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    # ---- Ket qua ----
    print()
    print("=" * 60)
    if failures:
        print(f"FAILED  ({len(failures)} loi):")
        for f in failures:
            print(f"  ✗ {f}")
        sys.exit(1)
    else:
        total_cases = len(CASES) + 2  # +1 subsec unit test, +1 merge test
        print(f"ALL PASS ({total_cases} kiem tra thanh cong)")
        sys.exit(0)


if __name__ == "__main__":
    main()
