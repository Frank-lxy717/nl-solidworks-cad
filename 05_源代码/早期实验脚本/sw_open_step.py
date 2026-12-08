# -*- coding: utf-8 -*-
"""找一个能用的 STEP 导入调用。"""
import os
import win32com.client as win32
import pythoncom

OUT = r"C:\Users\user\nl-cad\out"
STEP = os.path.join(OUT, "table.step")

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")
sw.Visible = True


def attempt(label, fn):
    try:
        r = fn()
        print(f"  OK   {label} -> {r!r}")
        return r
    except Exception as e:
        print(f"  FAIL {label} -> {e}")
        return None


imp = sw.GetImportFileData(STEP)
print("import data:", imp)

print("--- 各种导入方式 ---")
attempt("OpenDoc(STEP,1)",              lambda: sw.OpenDoc(STEP, 1))
attempt("OpenDoc6 4args",               lambda: sw.OpenDoc6(STEP, 1, 0, ""))
attempt("OpenDoc7 5args",               lambda: sw.OpenDoc7(STEP, 1, 0, "", None))
attempt("LoadFile2(STEP,'r')",          lambda: sw.LoadFile2(STEP, "r"))
attempt("LoadFile4 3args",              lambda: sw.LoadFile4(STEP, "r", imp))

doc = sw.ActiveDoc
print("--- ActiveDoc ---")
print("  ", repr(doc))
if doc is not None:
    try:
        print("   title:", doc.GetTitle)
        bs = doc.GetBodies2(0, True)
        print("   bodies:", len(bs) if bs else 0)
        b = doc.GetPartBox(True)
        print("   bbox(mm):", [round(v / 0.001, 1) for v in b])
        doc.ShowNamedView2("*Isometric", 7)
        doc.ViewZoomtofit2()
        print("   SaveBMP:", doc.SaveBMP(os.path.join(OUT, "imported.bmp"), 1600, 1200))
    except Exception as e:
        print("   inspect fail:", e)
