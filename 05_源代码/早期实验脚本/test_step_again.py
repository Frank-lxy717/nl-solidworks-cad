# -*- coding: utf-8 -*-
"""切换 3D Interconnect 后重试 STEP 导入，并试不同 openOption。"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

STEP = r"C:\Users\user\nl-cad\out\cq_box.step"

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")


def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


for opt in (0, 1, 2, 128):
    e, w = byref_i4(0), byref_i4(0)
    d = sw.OpenDoc6(STEP, 1, opt, "", e, w)
    print(f"openOption={opt:3d}  doc={d!r}  errors=0x{e.value:X}  warnings={w.value}", flush=True)
    if d is not None:
        try:
            print("    title:", d.GetTitle, flush=True)
            b = d.GetPartBox(True)
            print("    bbox(mm):", [round(v / 0.001, 1) for v in b], flush=True)
        except Exception as ex:
            print("    检查失败:", ex, flush=True)
        break
