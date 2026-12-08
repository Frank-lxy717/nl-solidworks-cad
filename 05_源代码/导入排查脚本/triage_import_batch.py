# -*- coding: utf-8 -*-
"""批量对照：确认 STEP 失败是'文件问题'还是'翻译器问题'。

每个用例单独一次调用，调用后立刻检查进程是否还活着。
不 ExitApp，不关文档。
"""
import os
import sys
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

SW_DOC_PART = 1


def alive(sw):
    try:
        return sw.RevisionNumber
    except Exception as ex:
        return f"DEAD({type(ex).__name__})"


def docs(sw):
    try:
        return sw.GetDocumentCount
    except Exception:
        return "?"


def run(sw, label, path, option=0):
    errs = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warns = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    try:
        m = sw.OpenDoc6(path, SW_DOC_PART, option, "", errs, warns)
        ok = m is not None and m is not False
        print(f"  {label:<46} -> {'OK ' if ok else 'nil'}  errors={errs.value:<8} warns={warns.value}  alive={alive(sw)} docs={docs(sw)}")
        return m
    except Exception as ex:
        print(f"  {label:<46} -> EXC {type(ex).__name__}: {str(ex)[:70]}  alive={alive(sw)}")
        return None


def main():
    pythoncom.CoInitialize()
    sw = win32.Dispatch("SldWorks.Application")
    print(f"SolidWorks {alive(sw)}  docs={docs(sw)}\n")

    cases = [
        ("SW导出的 STEP（复杂零件 u_link6）", r"E:\CAD建模\04_成品\u_link6.step"),
        ("SW导出的 STEP（简单桌子）", r"E:\CAD建模\04_成品\第一阶段_桌子\table.step"),
        ("CadQuery 导出的 STEP（10x6x2 方块）", None),  # 运行时生成
        ("SolidWorks 原生 SLDPRT（对照）", r"C:\Users\user\nl-cad\sca-ws\export5\from_sw\u_link5.SLDPRT"),
    ]

    # 运行时生成一个最小的 CadQuery STEP
    box_step = r"C:\Users\user\nl-cad\_import_probe\tiny_box.step"
    if not os.path.exists(box_step):
        try:
            import cadquery as cq
            cq.exporters.export(cq.Workplane("XY").box(10, 6, 2), box_step)
            print(f"已生成 {box_step}  ({os.path.getsize(box_step)} B)")
        except Exception as ex:
            print(f"生成失败: {ex}")
            box_step = None
    cases[2] = (cases[2][0], box_step)

    print("\n=== 不同文件 ===")
    for label, path in cases:
        if not path or not os.path.exists(path):
            print(f"  {label:<46} -> 文件不存在")
            continue
        run(sw, f"{label} [{os.path.getsize(path)}B]", path)

    print("\n=== 同一文件，不同 openOption ===")
    target = r"E:\CAD建模\04_成品\u_link6.step"
    for opt, name in [(0, "option=0 默认"), (1, "option=1 只读/静默"), (2, "option=2"),
                      (128, "option=128 无图形"), (4, "option=4"), (8, "option=8")]:
        run(sw, name, target, option=opt)

    print(f"\n最终: alive={alive(sw)} docs={docs(sw)}")


if __name__ == "__main__":
    main()
