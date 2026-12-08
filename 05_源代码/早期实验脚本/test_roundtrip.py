# -*- coding: utf-8 -*-
"""回环验证：现在（模板已修好）还能不能新建零件并导出 STEP。

如果能导不能入 -> 导入侧单独坏。
如果导出也失败  -> 转换器整体不可用。
"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

OUT = r"C:\Users\user\nl-cad\out"
RT = os.path.join(OUT, "roundtrip.step")
TPL = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2025\templates\gb_part.prtdot"

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")


def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


print("模板存在:", os.path.exists(TPL))

print("=== 1. NewDocument ===")
m = None
try:
    m = sw.NewDocument(TPL, 0, 0, 0)
    print("  ->", "OK" if m is not None else "None")
except Exception as ex:
    print("  EXC", type(ex).__name__, ex)

if m is not None:
    print("=== 2. 画方块 + 拉伸 ===")
    try:
        sk = m.SketchManager
        # 选上视基准面
        picked = False
        for f in m.FeatureManager.GetFeatures(True):
            try:
                nm = f.Name
            except Exception:
                continue
            if "上视" in nm or "Top Plane" in nm:
                m.ClearSelection2(True)
                f.Select2(False, 0)
                picked = True
                break
        print("  选中基准面:", picked)
        sk.InsertSketch(True)
        sk.CreateCornerRectangle(-0.05, -0.03, 0, 0.05, 0.03, 0)
        sk.InsertSketch(True)
        ok = m.FeatureManager.FeatureExtrusion3(
            True, False, False, 0, 0, 0.02, 0.02,
            False, False, False, False, 0, 0,
            False, False, False, False, True, True, True, 0, 0, False)
        print("  拉伸:", ok)
        b = m.GetPartBox(True)
        print("  bbox(mm):", [round(v / 0.001, 1) for v in b])
    except Exception as ex:
        print("  建模 EXC", type(ex).__name__, ex)

    print("=== 3. SaveAs3 -> STEP ===")
    try:
        ok = m.SaveAs3(RT, 0, 0)
        exists = os.path.exists(RT)
        sz = os.path.getsize(RT) if exists else 0
        print(f"  SaveAs3={ok}  exists={exists}  size={sz}")
    except Exception as ex:
        print("  导出 EXC", type(ex).__name__, ex)
        sz = 0

    print("=== 4. 读回刚导出的 STEP ===")
    if sz > 1000:
        try:
            sw.CloseDoc(m.GetTitle)
        except Exception as ex:
            print("  CloseDoc EXC", ex)
        e, w = byref_i4(0), byref_i4(0)
        d = sw.OpenDoc6(RT, 1, 0, "", e, w)
        print(f"  OpenDoc6 -> doc={'OK' if d is not None else 'None'} errors=0x{e.value:X}")
    else:
        print("  跳过：导出文件不存在或过小，说明导出也失败了")
