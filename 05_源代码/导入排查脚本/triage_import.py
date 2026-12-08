# -*- coding: utf-8 -*-
"""STEP 导入对照实验。

对照变量只有一个：路径里有没有中文。
A = 纯英文路径
B = 中文路径（E:\\CAD建模\\...）

安全约束：
  * 不调用 ExitApp，不关闭任何文档；
  * 每个用例前后都记录 ActiveDoc，确认当前打开的是哪个文件；
  * 如果成功打开了新文档，原样留着，由人来关。
"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

ASCII_PATH = r"C:\Users\user\nl-cad\_import_probe\probe_ascii.step"
CJK_PATH = r"E:\CAD建模\04_成品\u_link6.step"

SW_DOC_PART = 1


def active_doc(sw):
    try:
        d = sw.ActiveDoc
        if d is None:
            return None
    except Exception:
        return None
    try:
        t = d.GetTitle
        p = d.GetPathName
        return f"{t}  <{p}>"
    except Exception as ex:
        return f"<读取失败 {type(ex).__name__}>"


def doc_count(sw):
    try:
        return sw.GetDocumentCount
    except Exception as ex:
        return f"ERR {type(ex).__name__}"


def try_open(sw, path, label):
    print(f"\n{'=' * 66}")
    print(f"  {label}")
    print(f"  路径: {path}")
    print(f"  存在: {os.path.exists(path)}")
    print(f"  打开前 ActiveDoc: {active_doc(sw)}")
    print(f"  打开前 文档数    : {doc_count(sw)}")
    print(f"{'=' * 66}")

    result = {}

    # 方式 1：普通整数参数
    try:
        m = sw.OpenDoc6(path, SW_DOC_PART, 0, "", 0, 0)
        print(f"  OpenDoc6(裸 int)      -> {m!r}")
        result["plain"] = m
    except Exception as ex:
        print(f"  OpenDoc6(裸 int)      -> 异常 {type(ex).__name__}: {ex}")

    # 方式 2：byref 输出参数
    try:
        errs = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        warns = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        m = sw.OpenDoc6(path, SW_DOC_PART, 0, "", errs, warns)
        print(f"  OpenDoc6(byref)       -> {m!r}  errors={errs.value} warnings={warns.value}")
        result["byref"] = m
        result["errors"] = errs.value
        result["warnings"] = warns.value
    except Exception as ex:
        print(f"  OpenDoc6(byref)       -> 异常 {type(ex).__name__}: {ex}")

    # 方式 3：LoadFile4
    try:
        imp = None
        try:
            imp = sw.GetImportFileData(path)
            print(f"  GetImportFileData     -> {imp!r}")
        except Exception as ex:
            print(f"  GetImportFileData     -> 异常 {type(ex).__name__}: {ex}")
        errs = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        m = sw.LoadFile4(path, "r", imp, errs)
        print(f"  LoadFile4             -> {m!r}  errors={errs.value}")
        result["loadfile4"] = m
    except Exception as ex:
        print(f"  LoadFile4             -> 异常 {type(ex).__name__}: {ex}")

    print(f"\n  打开后 ActiveDoc: {active_doc(sw)}")
    print(f"  打开后 文档数    : {doc_count(sw)}")
    return result


def main():
    pythoncom.CoInitialize()
    sw = win32.Dispatch("SldWorks.Application")
    print(f"SolidWorks {sw.RevisionNumber}")
    print(f"启动时 ActiveDoc: {active_doc(sw)}")

    a = try_open(sw, ASCII_PATH, "用例 A：纯英文路径")
    b = try_open(sw, CJK_PATH, "用例 B：中文路径")

    print(f"\n{'=' * 66}")
    print("  汇总")
    print(f"{'=' * 66}")
    print(f"  A 英文路径: {a}")
    print(f"  B 中文路径: {b}")
    print(f"  最终 ActiveDoc: {active_doc(sw)}")
    print(f"  最终文档数    : {doc_count(sw)}")


if __name__ == "__main__":
    main()
