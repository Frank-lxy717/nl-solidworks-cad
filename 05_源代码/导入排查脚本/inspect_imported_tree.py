# -*- coding: utf-8 -*-
"""看导入得到的文档里有什么：特征树、是否哑实体。"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")

for doc in (sw.GetDocuments or []):
    try:
        title = doc.GetTitle
    except Exception:
        continue
    if "u_link6" not in title:
        continue
    print(f"=== {title} ===")
    try:
        feats = doc.FeatureManager.GetFeatures(True)
    except Exception as ex:
        print("  特征枚举失败:", type(ex).__name__, ex)
        continue
    print(f"  特征数: {len(feats) if feats else 0}")
    for f in (feats or [])[:30]:
        try:
            print(f"    {f.GetTypeName2():<26} {f.Name}")
        except Exception:
            print("    <读取失败>")
