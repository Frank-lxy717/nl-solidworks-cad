# -*- coding: utf-8 -*-
"""查 SW 已注册/已启用的插件，重点看 3D Interconnect。"""
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")


def call(obj, name):
    """兼容 属性/方法 两种形态。"""
    try:
        v = getattr(obj, name)
    except Exception as ex:
        return ("ATTR_ERR", str(ex))
    if not callable(v):
        return ("PROP", v)
    try:
        return ("CALL", v())
    except Exception as ex:
        return ("CALL_ERR", str(ex))


for attr in ("GetAddInNames", "GetUserPreferenceIntegerValue"):
    print(attr, "->", call(sw, attr), flush=True)

print("--- RevisionNumber ---", sw.RevisionNumber, flush=True)

# 逐个查 3D Interconnect 是否启用
for i in range(0, 12):
    try:
        name = sw.GetAddInName(i)
        en = sw.IsAddinEnabled(i)
        print(f"  [{i}] {name}  enabled={en}", flush=True)
    except Exception as ex:
        if i == 0:
            print("  GetAddInName(i) 不可用:", ex, flush=True)
        break
