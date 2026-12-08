# -*- coding: utf-8 -*-
"""最终确认：用 LoadFile2 导入一个尺寸完全已知的方块，看体积对不对。

方块 10 x 6 x 2 mm，理论体积 120 mm^3。
"""
import pythoncom
import win32com.client as win32

TINY = r"C:\Users\user\nl-cad\_import_probe\tiny_box.step"

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
print("导入前文档数:", sw.GetDocumentCount)

r = sw.LoadFile2(TINY, "r")
print("LoadFile2 返回:", r)

doc = sw.ActiveDoc
print("当前文档:", doc.GetTitle, "| 路径:", repr(doc.GetPathName))

bodies = doc.GetBodies2(0, True)
print("实体数:", len(bodies) if bodies else 0)
if bodies:
    body = bodies[0]
    mp = body.GetMassProperties(1.0)
    vol = mp[3] * 1e9      # m^3 -> mm^3
    area = mp[4] * 1e6     # m^2 -> mm^2
    print(f"体积: {vol:.4f} mm^3   (理论 120.0000, 误差 {vol-120:+.4f})")
    print(f"面积: {area:.4f} mm^2  (理论 184.0000, 误差 {area-184:+.4f})")
    print("面数:", body.GetFaceCount())
    b = body.GetBodyBox()
    print(f"包围盒: {(b[3]-b[0])*1000:.3f} x {(b[4]-b[1])*1000:.3f} x {(b[5]-b[2])*1000:.3f} mm  (理论 10 x 6 x 2)")

print("\n导入后文档数:", sw.GetDocumentCount)
