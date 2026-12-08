# -*- coding: utf-8 -*-
"""验证：3D Interconnect 开启时，STEP 是否其实已经打开、只是 OpenDoc6 没返回对象。"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

OUT = r"C:\Users\user\nl-cad\out"
STEP = os.path.join(OUT, "cq_box.step")

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")


def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


def titles():
    try:
        docs = sw.GetDocuments()
        if not docs:
            return []
        return [d.GetTitle for d in docs]
    except Exception as ex:
        return ["ERR:" + str(ex)]


print("=== 打开前文档 ===", flush=True)
for t in titles():
    print("   ", t, flush=True)

print("=== OpenDoc6 STEP ===", flush=True)
e, w = byref_i4(0), byref_i4(0)
doc = sw.OpenDoc6(STEP, 1, 0, "", e, w)
print(f"  返回: {doc!r}  errors={e.value} (0x{e.value:X})  warnings={w.value}", flush=True)

print("=== 打开后文档 ===", flush=True)
after = titles()
for t in after:
    print("   ", t, flush=True)

print("=== 按路径查 ===", flush=True)
try:
    d2 = sw.GetOpenDocumentByName(STEP)
    print("   GetOpenDocumentByName ->", d2, flush=True)
    if d2 is not None:
        print("   title:", d2.GetTitle, flush=True)
except Exception as ex:
    print("   EXC", ex, flush=True)

print("=== ActiveDoc ===", flush=True)
try:
    print("   ", sw.ActiveDoc, flush=True)
except Exception as ex:
    print("   EXC", ex, flush=True)
