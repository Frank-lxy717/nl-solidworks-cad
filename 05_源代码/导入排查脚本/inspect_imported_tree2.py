# -*- coding: utf-8 -*-
"""逐个属性试探，找出导入特征对象上哪些调用可用。"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")

doc = None
for d in (sw.GetDocuments or []):
    try:
        if "u_link6" in d.GetTitle:
            doc = d
            break
    except Exception:
        continue

if doc is None:
    raise SystemExit("没有找到 u_link6 文档")

feats = doc.FeatureManager.GetFeatures(True)
print("特征数:", len(feats) if feats else 0)
print()

for i, f in enumerate(feats or []):
    parts = []
    for attr in ("Name", "GetTypeName2", "GetTypeName", "GetTypeName2"):
        try:
            v = getattr(f, attr)
            if callable(v):
                v = v()
            parts.append(f"{attr}={v!r}")
            break
        except Exception:
            continue
    print(f"  [{i:2}] " + ("  ".join(parts) if parts else "<全部失败>"))
