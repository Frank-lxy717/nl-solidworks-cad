# -*- coding: utf-8 -*-
"""只读探针 2：确认 COM 连的是哪个 SolidWorks 实例，以及枚举接口到底能不能用。

关键点：如果 GetFirstDocument 坏掉，那么"导入前后文档数没变"这个结论
是不能作为证据的。改用 ActiveDoc + GetPathName 这条能用的路径。
"""
import pythoncom
import win32com.client as win32

def call(tag, fn):
    try:
        v = fn()
        print(f"  {tag:<28} OK   {v!r}")
        return v
    except Exception as ex:
        print(f"  {tag:<28} FAIL {type(ex).__name__}: {ex}")
        return None

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")

print("=== 会话身份 ===")
print("  RevisionNumber            ", call("RevisionNumber", lambda: sw.RevisionNumber))
print("  ActiveDoc                 ", call("ActiveDoc", lambda: sw.ActiveDoc))

doc = None
try:
    doc = sw.ActiveDoc
except Exception:
    pass

if doc is not None:
    print()
    print("=== 当前活动文档 ===")
    call("GetTitle", lambda: doc.GetTitle)
    call("GetPathName", lambda: doc.GetPathName)
    call("GetType", lambda: doc.GetType)
    call("GetSaveFlag", lambda: doc.GetSaveFlag)

print()
print("=== 枚举接口逐个试 ===")
call("GetDocuments", lambda: sw.GetDocuments)
call("GetFirstDocument", lambda: sw.GetFirstDocument)
call("GetDocumentCount", lambda: sw.GetDocumentCount)
call("GetOpenDocumentByName", lambda: sw.GetOpenDocumentByName(""))

print()
print("=== 成员是否存在（用 IDispatch 名字解析）===")
for name in ("GetDocuments", "GetFirstDocument", "GetDocumentCount",
             "GetOpenDocumentByName", "OpenDoc6", "LoadFile4", "ActiveDoc"):
    call(f"has {name}", lambda n=name: hasattr(sw, n))
