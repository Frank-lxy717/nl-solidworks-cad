# -*- coding: utf-8 -*-
"""用 IBody2 的方法验证导入几何。

对照基准（OCC 独立读取同一 STEP）：
    体积 14409.5511 mm^3 / 面积 9458.2652 mm^2 / 面 146 / 边 852
    SolidWorks 内部长度单位 = 米
"""
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
doc = sw.ActiveDoc
print("文档:", doc.GetTitle, "| 路径:", repr(doc.GetPathName), "\n")

bodies = doc.GetBodies2(0, True)
print("实体数:", len(bodies) if bodies else 0)
body = bodies[0]

print("\n--- 拓扑 ---")
for name in ("GetFaceCount", "GetEdgeCount"):
    try:
        print(f"  {name}: {getattr(body, name)()}")
    except Exception as ex:
        print(f"  {name}: 异常 {type(ex).__name__}: {str(ex)[:60]}")

print("\n--- 体积 / 面积 ---")
# IBody2.GetMassProperties(Density, CenterOfMass[out])
cofm = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_DISPATCH, None)
try:
    mp = body.GetMassProperties(1.0, cofm)
    print("  返回:", mp)
    if mp is not None:
        vals = list(mp)
        print(f"  数组长度: {len(vals)}")
        if len(vals) >= 1:
            print(f"  [0] 体积 {vals[0]*1e9:.4f} mm^3")
        if len(vals) >= 2:
            print(f"  [1] 面积 {vals[1]*1e6:.4f} mm^2")
        if len(vals) >= 3:
            print(f"  [2] 质量 {vals[2]:.6f}")
except Exception as ex:
    print(f"  GetMassProperties 异常 {type(ex).__name__}: {str(ex)[:90]}")

print("\n--- 包围盒 ---")
b = body.GetBodyBox()
x0, y0, z0, x1, y1, z1 = b[:6]
print(f"  x [{x0*1000:.3f}, {x1*1000:.3f}]  尺寸 {(x1-x0)*1000:.3f}")
print(f"  y [{y0*1000:.3f}, {y1*1000:.3f}]  尺寸 {(y1-y0)*1000:.3f}")
print(f"  z [{z0*1000:.3f}, {z1*1000:.3f}]  尺寸 {(z1-z0)*1000:.3f}")
