# -*- coding: utf-8 -*-
"""STEP 导入全面诊断：换接口、查文档状态、做导出回环。"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

OUT = r"C:\Users\user\nl-cad\out"
STEP = os.path.join(OUT, "cq_box.step")
TPL = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot"

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True


def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


def doc_state(tag):
    try:
        n = sw.GetDocumentCount
    except Exception as ex:
        n = "ERR:" + str(ex)
    try:
        ds = sw.GetDocuments
    except Exception as ex:
        ds = None
    titles = []
    if isinstance(ds, (list, tuple)):
        for d in ds:
            try:
                titles.append(d.GetTitle)
            except Exception:
                titles.append("?")
    print(f"  [{tag}] count={n} docs={titles}", flush=True)


doc_state("起始")

print("=== 1. GetImportFileData ===", flush=True)
imp = None
try:
    imp = sw.GetImportFileData(STEP)
    print("  ->", repr(imp), type(imp), flush=True)
except Exception as ex:
    print("  EXC", ex, flush=True)

print("=== 2. LoadFile4(imp) ===", flush=True)
try:
    e = byref_i4(0)
    d = sw.LoadFile4(STEP, "r", imp, e)
    print(f"  doc={d!r} errors=0x{e.value:X}", flush=True)
except Exception as ex:
    print("  EXC", ex, flush=True)

print("=== 3. LoadFile4(None) ===", flush=True)
try:
    e = byref_i4(0)
    d = sw.LoadFile4(STEP, "r", None, e)
    print(f"  doc={d!r} errors=0x{e.value:X}", flush=True)
except Exception as ex:
    print("  EXC", ex, flush=True)

print("=== 4. GetOpenDocSpec + OpenDoc7 ===", flush=True)
try:
    spec = sw.GetOpenDocSpec(STEP)
    print("  spec:", repr(spec), flush=True)
    spec.DocumentType = 1
    try:
        spec.Silent = True
    except Exception as ex:
        print("  set Silent:", ex, flush=True)
    d = sw.OpenDoc7(spec)
    print(f"  doc={d!r}", flush=True)
    if d is not None:
        print("  title:", d.GetTitle, flush=True)
except Exception as ex:
    print("  EXC", ex, flush=True)

doc_state("STEP 尝试后")

print("=== 5. 导出回环：SW 自己写 STEP 再读回 ===", flush=True)
rt = os.path.join(OUT, "roundtrip.step")
try:
    m = sw.NewDocument(TPL, 0, 0, 0)
    sm = m.SketchManager
    for f in m.FeatureManager.GetFeatures(True):
        if f.Name.strip() == "上视基准面":
            m.ClearSelection2(True)
            f.Select2(False, 0)
            break
    sm.InsertSketch(True)
    sm.CreateCornerRectangle(-0.05, -0.03, 0, 0.05, 0.03, 0)
    sm.InsertSketch(True)
    m.FeatureManager.FeatureExtrusion3(
        True, False, False, 0, 0, 0.02, 0.02,
        False, False, False, False, 0, 0,
        False, False, False, False, True, True, True, 0, 0, False)
    ok = m.SaveAs3(rt, 0, 0)
    sz = os.path.getsize(rt) if os.path.exists(rt) else 0
    print("  导出:", ok, "exists=", os.path.exists(rt), "size=", sz, flush=True)
    sw.CloseDoc(m.GetTitle)
    e, w = byref_i4(0), byref_i4(0)
    d = sw.OpenDoc6(rt, 1, 0, "", e, w)
    print(f"  读回: doc={d!r} errors=0x{e.value:X}", flush=True)
except Exception as ex:
    print("  EXC", ex, flush=True)

doc_state("结束")
