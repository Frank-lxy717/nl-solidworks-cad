# -*- coding: utf-8 -*-
"""诊断：NewDocument 之后的对象到底能用哪些成员。"""
import win32com.client as win32
import pythoncom, traceback

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True

tpl = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot"
model = sw.NewDocument(tpl, 0, 0, 0)
print("model repr:", repr(model))
print("sw.ActiveDoc:", repr(sw.ActiveDoc))

def tryit(label, fn):
    try:
        r = fn()
        print(f"  OK   {label} -> {r!r}")
    except Exception as e:
        print(f"  FAIL {label} -> {type(e).__name__}: {e}")

print("--- ModelDoc2 members ---")
tryit("GetTitle", lambda: model.GetTitle())
tryit("GetType", lambda: model.GetType())
tryit("GetPathName", lambda: model.GetPathName())
tryit("Extension", lambda: model.Extension)
tryit("FeatureManager", lambda: model.FeatureManager)
tryit("SketchManager", lambda: model.SketchManager)
tryit("SelectionManager", lambda: model.SelectionManager)
tryit("FirstFeature", lambda: model.FirstFeature())
tryit("FeatureManager.GetFeatureCount", lambda: model.FeatureManager.GetFeatureCount(True))
tryit("FeatureManager.GetFeatures", lambda: model.FeatureManager.GetFeatures(True))

print("--- 尝试直接按中文/英文名选中基准面 ---")
for nm in ["Front Plane", "上视基准面", "Top Plane", "前视基准面", "右视基准面"]:
    tryit(f"SelectByID2({nm})",
           lambda nm=nm: model.Extension.SelectByID2(nm, "PLANE", 0, 0, 0, False, 0, None, 0))

print("--- 当前选中了什么 ---")
tryit("SelectionManager.GetSelectedObjectCount2",
       lambda: model.SelectionManager.GetSelectedObjectCount2(-1))

print("--- FeatureManager 上按类型过滤 ---")
tryit("GetFeatures(True) type", lambda: type(model.FeatureManager.GetFeatures(True)))
