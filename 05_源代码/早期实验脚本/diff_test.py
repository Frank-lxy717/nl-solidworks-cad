# -*- coding: utf-8 -*-
"""对照实验：同样的 LoadFile4 / OpenDoc6 去打开 SW 原生 SLDPRT。"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

OUT = r"C:\Users\user\nl-cad\out"
TPL = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot"
NATIVE = os.path.join(OUT, "difftest.SLDPRT")

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True


def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


def select_plane(model, name):
    for f in model.FeatureManager.GetFeatures(True):
        try:
            if f.Name.strip() == name:
                model.ClearSelection2(True)
                return bool(f.Select2(False, 0))
        except Exception:
            pass
    return False


# 1) 造一个原生零件并保存
m = sw.NewDocument(TPL, 0, 0, 0)
assert select_plane(m, "上视基准面")
sm = m.SketchManager
sm.InsertSketch(True)
sm.CreateCornerRectangle(-0.05, -0.03, 0, 0.05, 0.03, 0)
sm.InsertSketch(True)
m.FeatureManager.FeatureExtrusion3(
    True, False, False, 0, 0, 0.02, 0.02,
    False, False, False, False, 0, 0,
    False, False, False, False, True, True, True, 0, 0, False)
print("SaveAs3:", m.SaveAs3(NATIVE, 0, 0), os.path.exists(NATIVE))
title = m.GetTitle
print("closing", title, "->", m.SaveAs3(NATIVE, 0, 0) and sw.CloseDoc(title))
sw.CloseDoc(title)

# 2) 用 LoadFile4 打开原生 SLDPRT
print("--- LoadFile4 原生 SLDPRT ---")
e = byref_i4(0)
imp = sw.GetImportFileData(NATIVE)
r = sw.LoadFile4(NATIVE, "r", imp, e)
print(f"  doc={r!r} errors={e.value} (0x{e.value:X})")

if r is None:
    print("--- OpenDoc6 原生 SLDPRT ---")
    e2, w2 = byref_i4(0), byref_i4(0)
    r = sw.OpenDoc6(NATIVE, 1, 0, "", e2, w2)
    print(f"  doc={r!r} errors={e2.value} (0x{e2.value:X}) warnings={w2.value}")

if r is not None:
    print("  原生文件导入成功 -> LoadFile4 本身没问题，问题在 STEP 转换")
    print("  title:", r.GetTitle)
else:
    print("  原生文件也失败 -> LoadFile4 在 API 层不可用")
