# -*- coding: utf-8 -*-
"""验证 LoadFile2 导入的 STEP 几何是否正确。

对照基准（来自 OCC/CadQuery 独立读取同一 STEP）：
    体积 14409.5511 mm^3
    面积 9458.2652 mm^2
    外形 110.0 x 17.5 x 30.0 mm
    实体 1 个
"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
doc = sw.ActiveDoc
print("文档:", doc.GetTitle, "| 路径:", repr(doc.GetPathName), "| 已保存:", doc.GetSaveFlag)

# --- 单位 ---
try:
    print("单位设置:", doc.Extension.GetUserPreferenceInteger(6, 0))  # swUnitsLinear
except Exception as ex:
    print("单位读取失败:", type(ex).__name__)

# --- 实体数 ---
swSolidBody = 0
try:
    bodies = doc.GetBodies2(swSolidBody, True)
    print("实体数:", len(bodies) if bodies else 0)
except Exception as ex:
    print("实体数读取失败:", type(ex).__name__, ex)

# --- 质量属性 ---
print("\n--- 质量属性 ---")
try:
    mp = doc.Extension.GetMassProperties(1, 0)   # 1 = 当前配置, 0 = 不换算
    print("原始返回:", mp)
except Exception as ex:
    print("GetMassProperties 失败:", type(ex).__name__, ex)

# --- 包围盒 ---
print("\n--- 包围盒 ---")
try:
    box = doc.Extension.GetBox(0)
    print("GetBox:", box)
except Exception as ex:
    print("GetBox 失败:", type(ex).__name__, ex)

# --- 特征树 ---
print("\n--- 特征树 ---")
try:
    f = doc.FirstFeature()
    n = 0
    while f is not None and n < 40:
        try:
            print(f"  {f.GetTypeName2():<28} {f.Name}")
        except Exception:
            print("  <读取失败>")
        f = f.GetNextFeature()
        n += 1
    print(f"  ... 共列出 {n} 个")
except Exception as ex:
    print("特征树读取失败:", type(ex).__name__, ex)

# --- 曲面/片体？ ---
print("\n--- 是否实体 ---")
try:
    sheet = doc.GetBodies2(1, True)   # swSheetBody = 1
    print("片体数:", len(sheet) if sheet else 0)
except Exception as ex:
    print("片体读取失败:", type(ex).__name__)
