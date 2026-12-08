# -*- coding: utf-8 -*-
"""早期绑定(gencache)后重试 STEP 导入。"""
import os, time
import win32com.client as win32
import pythoncom

OUT = r"C:\Users\user\nl-cad\out"
STEP = os.path.join(OUT, "table.step")

pythoncom.CoInitialize()
t0 = time.time()
print("EnsureDispatch ...", flush=True)
sw = win32.gencache.EnsureDispatch("SldWorks.Application")
print("  bound in %.1fs, rev=%s" % (time.time() - t0, sw.RevisionNumber), flush=True)
sw.Visible = True

print("--- 早期绑定下的导入 ---")
for label, fn in [
    ("LoadFile4(step,'',imp)", lambda: sw.LoadFile4(STEP, "", sw.GetImportFileData(STEP))),
    ("LoadFile4(step,'r',imp)", lambda: sw.LoadFile4(STEP, "r", sw.GetImportFileData(STEP))),
    ("OpenDoc6", lambda: sw.OpenDoc6(STEP, 1, 0, "", 0, 0)),
    ("OpenDoc", lambda: sw.OpenDoc(STEP, 1)),
]:
    try:
        r = fn()
        print(f"  {label} -> {r!r}")
        if r is not None:
            print("     title:", r.GetTitle)
            bs = r.GetBodies2(0, True)
            print("     bodies:", len(bs) if bs else 0)
            b = r.GetPartBox(True)
            print("     bbox(mm):", [round(v / 0.001, 1) for v in b])
            r.ShowNamedView2("*Isometric", 7)
            r.ViewZoomtofit2()
            print("     SaveBMP:", r.SaveBMP(os.path.join(OUT, "imported.bmp"), 1600, 1200))
            break
    except Exception as e:
        print(f"  {label} -> FAIL {e}")
