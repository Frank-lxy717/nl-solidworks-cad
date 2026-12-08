# -*- coding: utf-8 -*-
"""确认正在运行的 SolidWorks 到底装在哪个目录。"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")

for name in ("GetExecutablePath", "GetExecutablePath"):
    pass

try:
    print("GetExecutablePath:", sw.GetExecutablePath, flush=True)
except Exception as ex:
    print("GetExecutablePath EXC:", ex, flush=True)

try:
    print("RevisionNumber:", sw.RevisionNumber, flush=True)
except Exception as ex:
    print("rev EXC:", ex, flush=True)

# 直接用 GetUserPreferenceStringValue 拿安装路径相关的值不现实，改为从进程查
