# -*- coding: utf-8 -*-
"""验证 LoadFile2 导入的几何 —— 用 CreateMassProperty 和 Body2.GetBodyBox。

对照基准（OCC 独立读取同一 STEP）：
    体积 14409.5511 mm^3 / 面积 9458.2652 mm^2 / 外形 110.0 x 17.5 x 30.0 mm
"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
doc = sw.ActiveDoc
print("文档:", doc.GetTitle, "| 路径:", repr(doc.GetPathName))
print()

bodies = doc.GetBodies2(0, True)   # 0 = 实体
print("实体数:", len(bodies) if bodies else 0)
if not bodies:
    raise SystemExit("没有实体")

body = bodies[0]

# --- 包围盒（SolidWorks 内部单位是米）---
print("\n--- 包围盒 ---")
for method in ("GetBodyBox", "GetBodyBox2"):
    fn = getattr(body, method, None)
    if fn is None:
        print(f"  {method}: 不存在")
        continue
    try:
        b = fn()
        if b:
            x0, y0, z0, x1, y1, z1 = b[:6]
            print(f"  {method}: x[{x0*1000:.3f},{x1*1000:.3f}] "
                  f"y[{y0*1000:.3f},{y1*1000:.3f}] z[{z0*1000:.3f},{z1*1000:.3f}] mm")
            print(f"  尺寸: {(x1-x0)*1000:.3f} x {(y1-y0)*1000:.3f} x {(z1-z0)*1000:.3f} mm")
        else:
            print(f"  {method}: 返回空")
    except Exception as ex:
        print(f"  {method}: 异常 {type(ex).__name__}: {str(ex)[:60]}")

# --- 质量属性 ---
print("\n--- 质量属性 ---")
try:
    mp = doc.Extension.CreateMassProperty()
    print("  CreateMassProperty:", mp)
    mp.AddBodies(bodies)
    print(f"  体积 : {mp.Volume*1e9:.4f} mm^3")
    print(f"  面积 : {mp.SurfaceArea*1e6:.4f} mm^2")
    print(f"  质量 : {mp.Mass:.6f}")
    c = mp.CenterOfMass
    print(f"  重心 : ({c[0]*1000:.3f}, {c[1]*1000:.3f}, {c[2]*1000:.3f}) mm")
except Exception as ex:
    print("  失败:", type(ex).__name__, str(ex)[:120])

# --- 面数 ---
print("\n--- 拓扑统计 ---")
try:
    faces = body.GetFaces
    print("  面数:", len(faces) if faces else 0)
    edges = body.GetEdges
    print("  边数:", len(edges) if edges else 0)
except Exception as ex:
    print("  失败:", type(ex).__name__, str(ex)[:80])
