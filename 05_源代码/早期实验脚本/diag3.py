# -*- coding: utf-8 -*-
"""诊断3：按名字选中基准面 -> 画草图 -> 拉伸，验证完整建模链。"""
import win32com.client as win32
import pythoncom, traceback

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True
tpl = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot"
model = sw.NewDocument(tpl, 0, 0, 0)
print("title:", model.GetTitle)

TOP = "上视基准面"

def select_plane(name):
    feats = model.FeatureManager.GetFeatures(True)
    for f in feats:
        try:
            if f.Name.strip() == name:
                model.ClearSelection2(True)
                ok = f.Select2(False, 0)
                n = model.SelectionManager.GetSelectedObjectCount2(-1)
                print(f"  Select2({name}) -> {ok}, selected={n}")
                return bool(ok)
        except Exception as e:
            print("  iter err:", e)
    return False

print("--- select top plane ---")
assert select_plane(TOP), "选不中上视基准面"

print("--- sketch ---")
sm = model.SketchManager
print("  InsertSketch:", sm.InsertSketch(True))
print("  CreateCornerRectangle:", sm.CreateCornerRectangle(-0.6, -0.3, 0, 0.6, 0.3, 0))
print("  InsertSketch(exit):", sm.InsertSketch(True))

print("--- extrude 30mm ---")
fm = model.FeatureManager
try:
    f = fm.FeatureExtrusion3(
        True, False, False,
        0, 0, 0.03, 0.03,
        False, False, False, False,
        0, 0,
        False, False, False, False,
        True, True, True,
        0, 0, False)
    print("  FeatureExtrusion3 ->", f)
except Exception:
    traceback.print_exc()

print("--- result ---")
try:
    print("  body count:", model.GetBodies2(0, True))
except Exception as e:
    print("  GetBodies2 fail:", e)
try:
    model.ShowNamedView2("*Isometric", 7)
    model.ViewZoomtofit2()
except Exception as e:
    print("  view fail:", e)
