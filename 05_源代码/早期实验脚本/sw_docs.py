# -*- coding: utf-8 -*-
"""枚举当前打开的所有文档，确认是否可以安全重启 SW。"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")

docs = []
try:
    d = sw.GetFirstDocument()
    while d is not None and len(docs) < 200:
        try:
            docs.append((d.GetTitle, d.GetPathName, bool(d.GetSaveFlag)))
        except Exception as ex:
            docs.append(("ERR", str(ex), None))
        d = sw.GetNextDocument(d)
except Exception as ex:
    print("枚举失败:", ex)

print("打开文档数:", len(docs))
for t, p, dirty in docs:
    print("  [%s] %s  %s" % ("未保存" if dirty else "已保存", t, p or "(无路径)"))
