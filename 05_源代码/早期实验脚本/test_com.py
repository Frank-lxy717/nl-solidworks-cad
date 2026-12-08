# -*- coding: utf-8 -*-
"""最小连通性测试：能不能从 Python 拉起并操作 SolidWorks。"""
import sys, time
import win32com.client as win32
import pythoncom

def main():
    pythoncom.CoInitialize()
    t0 = time.time()
    print("Dispatching SldWorks.Application ...", flush=True)
    sw = win32.Dispatch("SldWorks.Application")
    print("  ok, %.1fs" % (time.time() - t0), flush=True)

    sw.Visible = True
    print("  RevisionNumber :", sw.RevisionNumber, flush=True)
    print("  Version        :", sw.Version, flush=True)

    tpl = sw.GetUserPreferenceStringValue(8)  # swDefaultTemplatePart
    print("  default part template:", tpl, flush=True)

    model = sw.NewDocument(tpl, 0, 0, 0) if tpl else None
    print("  NewDocument ->", model, flush=True)

    if model:
        print("  doc title:", model.GetTitle(), flush=True)
        # 画一个 100x60x20 mm 的方块，验证 API 真的能建几何
        sm = model.SketchManager
        sm.InsertSketch(True)
        sm.CreateCornerRectangle(-0.05, -0.03, 0, 0.05, 0.03, 0)
        sm.InsertSketch(True)
        feat = model.FeatureManager.FeatureExtrusion3(
            True, False, False, 0, 0, 0.02, 0.02,
            False, False, False, False, 0, 0,
            False, False, False, False,
            True, True, True, 0, 0, False)
        print("  FeatureExtrusion3 ->", feat, flush=True)
        model.ViewZoomtofit2()

    print("DONE", flush=True)

if __name__ == "__main__":
    main()
