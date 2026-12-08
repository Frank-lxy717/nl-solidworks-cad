# -*- coding: utf-8 -*-
"""诊断2：用 7 参数 SelectByID2，以及遍历 GetFeatures 找基准面。"""
import win32com.client as win32
import pythoncom

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True

tpl = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot"
model = sw.NewDocument(tpl, 0, 0, 0)
print("title:", model.GetTitle)

feats = model.FeatureManager.GetFeatures(True)
print("feature count:", len(feats))
print("--- enumerate ---")
for i, f in enumerate(feats):
    try:
        nm = f.Name
    except Exception as e:
        nm = f"<no name: {e}>"
    try:
        tn = f.GetTypeName2()
    except Exception as e:
        tn = f"<no type: {e}>"
    print(f"  [{i}] name={nm!r} type={tn!r}")

print("--- 7 参数 SelectByID2 ---")
for nm in ["Front Plane", "上视基准面", "Top Plane", "前视基准面"]:
    model.ClearSelection2(True)
    try:
        r = model.Extension.SelectByID2(nm, "PLANE", 0, 0, 0, False, 0)
        print(f"  {nm!r} -> {r}  selected={model.SelectionManager.GetSelectedObjectCount2(-1)}")
    except Exception as e:
        print(f"  {nm!r} -> FAIL {e}")

print("--- 从 GetFeatures 里选 RefPlane ---")
for f in feats:
    try:
        if f.GetTypeName2() == "RefPlane":
            model.ClearSelection2(True)
            ok = f.Select2(False, 0)
            print(f"  Select2({f.Name!r}) -> {ok} count={model.SelectionManager.GetSelectedObjectCount2(-1)}")
    except Exception as e:
        print("  fail", e)
