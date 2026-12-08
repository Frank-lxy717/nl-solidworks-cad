# -*- coding: utf-8 -*-
"""集中测试 STEP 导入通道：分别用 SW 自己写的、CadQuery 写的、和最小的方块。"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

OUT = r"C:\Users\user\nl-cad\out"
TARGETS = [
    ("SW自己写的桌子", os.path.join(OUT, "table.step")),
    ("CadQuery桌子",   os.path.join(OUT, "cq_table.step")),
    ("CadQuery方块",   os.path.join(OUT, "cq_box.step")),
]

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True
print("rev:", sw.RevisionNumber, flush=True)


def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


def try_load(path):
    if not os.path.exists(path):
        print("  文件不存在:", path)
        return None

    # A. LoadFile4
    try:
        imp = sw.GetImportFileData(path)
        e = byref_i4(0)
        m = sw.LoadFile4(path, "r", imp, e)
        print(f"  LoadFile4  -> doc={m!r}  errors={e.value} (0x{e.value:X})", flush=True)
        if m is not None:
            return m
    except Exception as ex:
        print(f"  LoadFile4  -> EXC {ex}", flush=True)

    # B. OpenDoc6
    try:
        e, w = byref_i4(0), byref_i4(0)
        m = sw.OpenDoc6(path, 1, 0, "", e, w)
        print(f"  OpenDoc6   -> doc={m!r}  errors={e.value} (0x{e.value:X}) warnings={w.value}", flush=True)
        if m is not None:
            return m
    except Exception as ex:
        print(f"  OpenDoc6   -> EXC {ex}", flush=True)

    # C. 先建空零件再 LoadFile4
    try:
        tpl = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot"
        sw.NewDocument(tpl, 0, 0, 0)
        imp = sw.GetImportFileData(path)
        e = byref_i4(0)
        m = sw.LoadFile4(path, "r", imp, e)
        print(f"  LoadFile4(先建文档) -> doc={m!r} errors={e.value}", flush=True)
        if m is not None:
            return m
    except Exception as ex:
        print(f"  LoadFile4(先建文档) -> EXC {ex}", flush=True)

    return None


for label, path in TARGETS:
    print(f"=== {label}: {os.path.basename(path)} ===", flush=True)
    doc = try_load(path)
    if doc is not None:
        try:
            print("    title:", doc.GetTitle, flush=True)
            bs = doc.GetBodies2(0, True)
            print("    bodies:", len(bs) if bs else 0, flush=True)
            b = doc.GetPartBox(True)
            print("    bbox(mm):", [round(v / 0.001, 1) for v in b], flush=True)
            doc.ShowNamedView2("*Isometric", 7)
            doc.ViewZoomtofit2()
            doc.SaveBMP(os.path.join(OUT, "imported_%s.bmp" % os.path.basename(path).split(".")[0]), 1600, 1200)
            print("    -> 导入成功", flush=True)
        except Exception as ex:
            print("    检查失败:", ex, flush=True)
    else:
        print("    -> 导入失败", flush=True)
