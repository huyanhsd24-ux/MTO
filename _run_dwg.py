#!/usr/bin/env python3
"""
_run_dwg.py - Helper chay mto_from_dwg voi danh sach file tu filelist
Tranh loi duong dan co ky tu dac biet khi truyen qua bat file
"""
import sys, os, importlib.util

def main():
    if len(sys.argv) < 3:
        print("Usage: python _run_dwg.py filelist.tmp mto_from_dwg.py")
        sys.exit(1)
    
    filelist_path = sys.argv[1]
    script_path   = sys.argv[2]
    
    # Doc danh sach file
    if not os.path.exists(filelist_path):
        print(f"[LOI] Khong tim thay filelist: {filelist_path}")
        sys.exit(1)
    
    with open(filelist_path, 'r', encoding='utf-8', errors='replace') as f:
        files = [line.strip().strip('"').strip("'") 
                 for line in f.readlines() 
                 if line.strip()]
    
    # Loc file ton tai
    valid = []
    for f in files:
        if os.path.exists(f):
            valid.append(f)
        else:
            print(f"[CANH BAO] Khong tim thay: {f}")
    
    if not valid:
        print("[LOI] Khong co file hop le nao!")
        sys.exit(1)
    
    print(f"Da chon {len(valid)} file DWG:")
    for f in valid:
        print(f"  {f}")
    print()
    
    # Load va chay mto_from_dwg.main()
    spec = importlib.util.spec_from_file_location("mto_from_dwg", script_path)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    m.main(valid)

if __name__ == "__main__":
    main()
