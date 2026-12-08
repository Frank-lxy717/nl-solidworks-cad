# -*- coding: utf-8 -*-
"""用 VARIANT(VT_BYREF) 手工构造 [out] 参数，重试 STEP 导入。"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

OUT = r"C:\Users\user\nl-cad\out"
STEP = os.path.join(OUT, "table.step")

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True
print("rev:", sw.RevisionNumber, flush=True)

def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)

model = None

# --- LoadFile4(FileName, ArgString, ImportData, Errors)
for argstr in ("r", ""):
    try:
        imp = sw.GetImportFileData(STEP)
        errs = byref_i4(0)
        model = sw.LoadFile4(STEP, argstr, imp, errs)
        print(f"LoadFile4(argstr={argstr!r}) -> {model!r}  errors={errs.value}", flush=True)
        if model is not None:
            break
    except Exception as e:
        print(f"LoadFile4(argstr={argstr!r}) FAIL {e}", flush=True)

# --- OpenDoc6(FileName, Type, Options, Configuration, Errors, Warnings)
if model is None:
    try:
        e1, w1 = byref_i4(0), byref_i4(0)
        model = sw.OpenDoc6(STEP, 1, 0, "", e1, w1)
        print(f"OpenDoc6 -> {model!r}  errors={e1.value} warnings={w1.value}", flush=True)
    except Exception as e:
        print("OpenDoc6 FAIL", e, flush=True)

if model is None:
    print("=== 所有 API 导入方式均失败 ===", flush=True)
    raise SystemExit(2)

print("title:", model.GetTitle, flush=True)
bs = model.GetBodies2(0, True)
print("bodies:", len(bs) if bs else 0, flush=True)
b = model.GetPartBox(True)
print("bbox(mm):", [round(v / 0.001, 1) for v in b], flush=True)
model.ShowNamedView2("*Isometric", 7)
model.ViewZoomtofit2()
print("SaveBMP:", model.SaveBMP(os.path.join(OUT, "imported.bmp"), 1600, 1200), flush=True)
