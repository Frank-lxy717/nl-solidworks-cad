# -*- coding: utf-8 -*-
"""只读：打印当前默认模板设置。"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")

for i, name in [(8, "零件"), (9, "装配体"), (10, "工程图")]:
    try:
        print(f"[{i}] {name}: {sw.GetUserPreferenceStringValue(i)!r}", flush=True)
    except Exception as ex:
        print(f"[{i}] {name}: EXC {ex}", flush=True)
