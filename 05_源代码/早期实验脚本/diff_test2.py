# -*- coding: utf-8 -*-
"""决定性对照：OpenDoc6 打开 SW 原生 SLDPRT。"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

OUT = r"C:\Users\user\nl-cad\out"
NATIVE = os.path.join(OUT, "difftest.SLDPRT")
STEP = os.path.join(OUT, "cq_box.step")

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True


def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


for label, path in [("原生 SLDPRT", NATIVE), ("STEP 方块", STEP)]:
    print(f"=== {label} ===", flush=True)
    if not os.path.exists(path):
        print("  文件不存在", flush=True)
        continue
    try:
        e, w = byref_i4(0), byref_i4(0)
        doc = sw.OpenDoc6(path, 1, 0, "", e, w)
        print(f"  OpenDoc6 -> {doc!r} errors={e.value} (0x{e.value:X}) warnings={w.value}", flush=True)
        if doc is not None:
            print("  title:", doc.GetTitle, flush=True)
            b = doc.GetPartBox(True)
            print("  bbox(mm):", [round(v / 0.001, 1) for v in b], flush=True)
    except Exception as ex:
        print("  EXC", ex, flush=True)
