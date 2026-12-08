# -*- coding: utf-8 -*-
"""STEP 导入排查 —— 单步执行，每步检查进程是否还活着。

原则：
  * 一次只试一种调用，失败立刻停下看状态；
  * 不 ExitApp，不关文档；
  * 若成功打开，保留文档，由人决定关不关。

用法：
  python triage_import2.py ascii    # 纯英文路径
  python triage_import2.py cjk      # 中文路径
  python triage_import2.py state    # 只看状态
"""
import sys
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

PATHS = {
    "ascii": r"C:\Users\user\nl-cad\_import_probe\probe_ascii.step",
    "cjk": r"E:\CAD建模\04_成品\u_link6.step",
    "native": r"C:\Users\user\nl-cad\sca-ws\export5\from_sw\u_link5.SLDPRT",
}

SW_DOC_PART = 1


def sw_alive(sw):
    try:
        return sw.RevisionNumber
    except Exception as ex:
        return f"DEAD({type(ex).__name__})"


def state(sw, tag):
    try:
        n = sw.GetDocumentCount
    except Exception as ex:
        n = f"ERR({type(ex).__name__})"
    try:
        d = sw.ActiveDoc
        title = d.GetTitle if d is not None else None
        path = d.GetPathName if d is not None else None
    except Exception as ex:
        title = path = f"ERR({type(ex).__name__})"
    print(f"  [{tag}] alive={sw_alive(sw)} docs={n} active={title!r} path={path!r}")
    return n, title


def main():
    mode = sys.argv[1] if len(sys.argv) > 1 else "state"
    pythoncom.CoInitialize()
    sw = win32.Dispatch("SldWorks.Application")
    print(f"SolidWorks {sw_alive(sw)}")
    state(sw, "初始")

    if mode == "state":
        return

    # 允许直接传一个任意路径，方便做多文件对照
    path = sys.argv[2] if len(sys.argv) > 2 else PATHS[mode]
    print(f"\n目标文件: {path}")
    print(f"文件存在: {os.path.exists(path)}")
    print(f"路径含非 ASCII: {not path.isascii()}")

    # ---- 调用 1：OpenDoc6，byref 输出参数 ----
    print("\n--- 调用 1: OpenDoc6(path, 1, 0, '', byref, byref) ---")
    errs = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warns = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    try:
        m = sw.OpenDoc6(path, SW_DOC_PART, 0, "", errs, warns)
        print(f"  返回: {m!r}")
        print(f"  errors={errs.value}  warnings={warns.value}")
    except Exception as ex:
        print(f"  异常: {type(ex).__name__}: {ex}")
    state(sw, "调用1后")


if __name__ == "__main__":
    main()
