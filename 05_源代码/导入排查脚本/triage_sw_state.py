# -*- coding: utf-8 -*-
"""只读探针：当前这个 SolidWorks 实例到底是活的还是'僵尸代理'。

不打开任何文件，只调用最简单的属性/方法。如果连 RevisionNumber 都能读、
但 GetFirstDocument 报 MEMBERNOTFOUND，那就是拿到了正在退出的进程的代理
（和报告 6.5 节那个 ExitApp 异步问题是同一类）。
"""
import sys
import pythoncom
import win32com.client as win32

def probe(tag, fn):
    try:
        v = fn()
        print(f"  {tag:<24} OK   {v!r}")
        return True
    except Exception as ex:
        code = getattr(ex, "args", (None,))
        print(f"  {tag:<24} FAIL {type(ex).__name__}: {ex}")
        return False

pythoncom.CoInitialize()

print("=== 后期绑定 Dispatch ===")
sw = win32.Dispatch("SldWorks.Application")
probe("RevisionNumber", lambda: sw.RevisionNumber)
probe("GetProcessID", lambda: sw.GetProcessID())
probe("GetDocumentCount", lambda: sw.GetDocumentCount())
probe("GetFirstDocument", lambda: sw.GetFirstDocument())
probe("ActiveDoc", lambda: sw.ActiveDoc)
probe("GetUserPreferenceStringValue", lambda: sw.GetUserPreferenceStringValue(8))

print()
print("=== 本次进程 PID（Python 自己） ===")
import os
print("  python pid:", os.getpid())
print()
print("=== PATH 上能否找到 SLDWORKS ===")
print("  exe:", sys.executable)
