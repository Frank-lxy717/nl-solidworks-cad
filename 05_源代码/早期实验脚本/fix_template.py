# -*- coding: utf-8 -*-
"""查/设 SolidWorks 默认模板，然后重测 STEP 导入。"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

STEP = r"C:\Users\user\nl-cad\out\cq_box.step"

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")

# swUserPreferenceStringValue_e: 8=零件 9=装配体 10=工程图
LABELS = [(8, "零件"), (9, "装配体"), (10, "工程图")]
print("=== 当前默认模板 ===", flush=True)
for i, name in LABELS:
    try:
        print(f"  [{i}] {name}: {sw.GetUserPreferenceStringValue(i)!r}", flush=True)
    except Exception as ex:
        print(f"  [{i}] {name}: EXC {ex}", flush=True)

# 找模板文件
cand_dirs = [
    r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates",
    r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025",
]
found = {}
for d in cand_dirs:
    if not os.path.isdir(d):
        continue
    for dp, dn, fn in os.walk(d):
        for f in fn:
            lo = f.lower()
            p = os.path.join(dp, f)
            if lo.endswith(".prtdot") and ("gb" in lo or "part" not in found):
                found["part"] = p
            if lo.endswith(".asmdot") and ("gb" in lo or "asm" not in found):
                found["asm"] = p
            if lo.endswith(".drwdot") and "drw" not in found:
                found["drw"] = p
print("=== 找到的模板 ===", flush=True)
for k, v in found.items():
    print(f"  {k}: {v}", flush=True)

print("=== 设置默认模板 ===", flush=True)
mapping = {"part": 8, "asm": 9, "drw": 10}
for k, idx in mapping.items():
    if k in found:
        try:
            ok = sw.SetUserPreferenceStringValue(idx, found[k])
            now = sw.GetUserPreferenceStringValue(idx)
            print(f"  [{idx}] set={ok} -> {now!r}", flush=True)
        except Exception as ex:
            print(f"  [{idx}] EXC {ex}", flush=True)

print("=== 重测 STEP 导入 ===", flush=True)
def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)

e, w = byref_i4(0), byref_i4(0)
d = sw.OpenDoc6(STEP, 1, 0, "", e, w)
print(f"  OpenDoc6 -> doc={d!r} errors=0x{e.value:X} warnings={w.value}", flush=True)
if d is not None:
    try:
        print("  title:", d.GetTitle, flush=True)
        b = d.GetPartBox(True)
        print("  bbox(mm):", [round(v / 0.001, 1) for v in b], flush=True)
    except Exception as ex:
        print("  check EXC", ex, flush=True)
