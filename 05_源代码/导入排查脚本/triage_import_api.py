# -*- coding: utf-8 -*-
"""最后一轮 API 入口尝试：OpenDoc7 + DocumentSpecification，以及 LoadFile 系列。

每个入口单独 try，失败不影响下一个。不 ExitApp，不关文档。
"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

STEP = r"E:\CAD建模\04_成品\u_link6.step"
TINY = r"C:\Users\user\nl-cad\_import_probe\tiny_box.step"
SW_DOC_PART = 1


def alive(sw):
    try:
        return sw.RevisionNumber
    except Exception as ex:
        return f"DEAD({type(ex).__name__})"


def n_docs(sw):
    try:
        return sw.GetDocumentCount
    except Exception:
        return "?"


def attempt(label, fn):
    try:
        r = fn()
        print(f"  {label:<44} -> {r!r}")
        return r
    except Exception as ex:
        print(f"  {label:<44} -> EXC {type(ex).__name__}: {str(ex)[:80]}")
        return None


def main():
    pythoncom.CoInitialize()
    sw = win32.Dispatch("SldWorks.Application")
    print(f"SolidWorks {alive(sw)} docs={n_docs(sw)}")
    print(f"STEP: {STEP} exists={os.path.exists(STEP)}\n")

    # --- 1. OpenDoc7 + DocumentSpecification ---
    print("=== 1. OpenDoc7 + GetOpenDocSpec ===")
    spec = attempt("GetOpenDocSpec", lambda: sw.GetOpenDocSpec(STEP))
    if spec is not None:
        attempt("spec.FileName", lambda: spec.FileName)
        attempt("spec.DocumentType", lambda: spec.DocumentType)
        attempt("spec.SetDocumentType(1)", lambda: spec.SetDocumentType(SW_DOC_PART))
        attempt("spec.Silent", lambda: spec.Silent)
        attempt("spec.Error", lambda: spec.Error)
        err = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        m = attempt("OpenDoc7(spec, byref)",
                    lambda: sw.OpenDoc7(spec, err))
        print(f"      errors={err.value}   docs={n_docs(sw)} alive={alive(sw)}")

    # --- 2. OpenDoc4 ---
    print("\n=== 2. OpenDoc4 ===")
    e1 = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    e2 = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    m = attempt("OpenDoc4(path,1,'',byref,byref)",
                lambda: sw.OpenDoc4(STEP, SW_DOC_PART, "", e1, e2))
    print(f"      errors={e1.value} warnings={e2.value}  docs={n_docs(sw)}")

    # --- 3. LoadFile 系列 ---
    print("\n=== 3. LoadFile 系列 ===")
    for name in ("LoadFile", "LoadFile2", "LoadFile3"):
        fn = getattr(sw, name, None)
        if fn is None:
            print(f"  {name:<44} -> 属性不存在")
            continue
        attempt(f"{name}(path,'r')", lambda f=fn: f(STEP, "r"))

    print(f"\n最终 docs={n_docs(sw)} alive={alive(sw)}")


if __name__ == "__main__":
    main()
