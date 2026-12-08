# -*- coding: utf-8 -*-
"""通过 SolidWorks 自己的接口正常退出（不强制结束进程）。

退出前先检查所有文档的未保存标志；有任何未保存文档就中止，不做任何事。
"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")

try:
    docs = sw.GetDocuments
except Exception as ex:
    docs = []
    print(f"枚举失败: {type(ex).__name__}: {ex}")

print(f"打开文档数: {len(docs) if docs else 0}")

dirty = []
for d in (docs or []):
    try:
        title = d.GetTitle
        unsaved = bool(d.GetSaveFlag)
        print(f"  [{'未保存' if unsaved else '已保存'}] {title}")
        if unsaved:
            dirty.append(title)
    except Exception as ex:
        print(f"  [读取失败] {type(ex).__name__}")

if dirty:
    print(f"\n有 {len(dirty)} 个未保存文档，中止退出: {dirty}")
else:
    print("\n全部已保存，执行正常退出...")
    try:
        sw.ExitApp()
        print("ExitApp() 已调用")
    except Exception as ex:
        print(f"ExitApp 异常: {type(ex).__name__}: {ex}")
