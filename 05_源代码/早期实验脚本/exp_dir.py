# -*- coding: utf-8 -*-
"""实验：拉伸方向到底由哪个参数控制；以及 SaveAs3 是否可用。"""
import win32com.client as win32
import pythoncom

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True
TPL = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot"
TOP = "上视基准面"
M = 0.001


def select_plane(model, name):
    for f in model.FeatureManager.GetFeatures(True):
        try:
            if f.Name.strip() == name:
                model.ClearSelection2(True)
                return bool(f.Select2(False, 0))
        except Exception:
            pass
    return False


def experiment(label, flip, dir_, depth_mm):
    model = sw.NewDocument(TPL, 0, 0, 0)
    assert select_plane(model, TOP)
    sm = model.SketchManager
    sm.InsertSketch(True)
    sm.CreateCornerRectangle(-0.6 * 1.0, -0.3, 0, 0.6, 0.3, 0)  # 1200 x 600 占位
    sm.InsertSketch(True)
    f = model.FeatureManager.FeatureExtrusion3(
        True, flip, dir_,
        0, 0, depth_mm * M, depth_mm * M,
        False, False, False, False, 0, 0,
        False, False, False, False,
        True, True, True,
        0, 0, False)
    b = model.GetPartBox(True)
    y = (round(b[1] / M, 1), round(b[4] / M, 1))
    print(f"  {label}: y_span={y}  feature={'OK' if f else 'None'}", flush=True)
    return model


print("=== 拉伸方向实验 (目标: 让 y 到负数) ===", flush=True)
experiment("flip=False dir=False depth=720", False, False, 720)
experiment("flip=True  dir=False depth=720", True,  False, 720)
experiment("flip=False dir=True  depth=720", False, True,  720)
experiment("flip=True  dir=True  depth=720", True,  True,  720)

print("=== 保存实验 ===", flush=True)
m = sw.ActiveDoc
for meth, args in [("SaveAs3", (r"C:\Users\user\nl-cad\out\probe.SLDPRT", 0, 0)),
                   ("SaveAs2", (r"C:\Users\user\nl-cad\out\probe2.SLDPRT", 0, True, False))]:
    try:
        r = getattr(m, meth)(*args)
        print(f"  model.{meth}{args} -> {r}", flush=True)
    except Exception as e:
        print(f"  model.{meth} FAIL -> {e}", flush=True)
