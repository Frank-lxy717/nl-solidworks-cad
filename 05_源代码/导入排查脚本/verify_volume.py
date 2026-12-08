# -*- coding: utf-8 -*-
"""取证：导入体的体积 / 面积。判据是体积，不是包围盒。"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
doc = sw.ActiveDoc
body = doc.GetBodies2(0, True)[0]

print("=== GetMassProperties(密度) 不同写法 ===")
for label, fn in [
    ("GetMassProperties(1.0)", lambda: body.GetMassProperties(1.0)),
    ("GetMassProperties()", lambda: body.GetMassProperties()),
]:
    try:
        r = fn()
        print(f"  {label} -> {r!r}")
        if r is not None:
            v = list(r)
            print(f"    长度 {len(v)}: {[round(x, 4) for x in v[:8]]}")
    except Exception as ex:
        print(f"  {label} -> {type(ex).__name__}: {str(ex)[:80]}")

print("\n=== 用模型文档层面的质量属性 ===")
for label, fn in [
    ("doc.GetMassProperties2", lambda: doc.GetMassProperties2(1, 0, 0)),
    ("doc.GetMassProperties", lambda: doc.GetMassProperties(1, 0)),
    ("doc.Extension.GetMassProperties2", lambda: doc.Extension.GetMassProperties2()),
]:
    try:
        r = fn()
        print(f"  {label} -> {r!r}")
    except Exception as ex:
        print(f"  {label} -> {type(ex).__name__}: {str(ex)[:80]}")
