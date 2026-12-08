# -*- coding: utf-8 -*-
"""对照组测试：如果真的只有 STEP 坏，其它格式应该能进。

手写一个最小 ASCII STL（100x60x20 mm 方块，12 个三角形），
然后连同 STEP 一起，逐个尝试 OpenDoc6。
"""
import os
import pythoncom
import win32com.client as win32
from win32com.client import VARIANT

OUT = r"C:\Users\user\nl-cad\out"
STEP = os.path.join(OUT, "cq_box.step")
STL = os.path.join(OUT, "probe_box.stl")


def write_box_stl(path, dx, dy, dz):
    """写一个轴对齐长方体 STL，单位 mm。"""
    x0, y0, z0 = 0.0, 0.0, 0.0
    x1, y1, z1 = dx, dy, dz
    # 8 个顶点
    p = [
        (x0, y0, z0), (x1, y0, z0), (x1, y1, z0), (x0, y1, z0),
        (x0, y0, z1), (x1, y0, z1), (x1, y1, z1), (x0, y1, z1),
    ]
    # 每个面：4 个顶点索引 + 法向
    faces = [
        ((0, 2, 1), (0, 3, 2), (0.0, 0.0, -1.0)),   # 底 -Z
        ((4, 5, 6), (4, 6, 7), (0.0, 0.0, 1.0)),    # 顶 +Z
        ((0, 1, 5), (0, 5, 4), (0.0, -1.0, 0.0)),   # 前 -Y
        ((3, 7, 6), (3, 6, 2), (0.0, 1.0, 0.0)),    # 后 +Y
        ((0, 4, 7), (0, 7, 3), (-1.0, 0.0, 0.0)),   # 左 -X
        ((1, 2, 6), (1, 6, 5), (1.0, 0.0, 0.0)),    # 右 +X
    ]
    lines = ["solid probe_box"]
    for t1, t2, n in faces:
        for tri in (t1, t2):
            lines.append(f"  facet normal {n[0]} {n[1]} {n[2]}")
            lines.append("    outer loop")
            for i in tri:
                v = p[i]
                lines.append(f"      vertex {v[0]} {v[1]} {v[2]}")
            lines.append("    endloop")
            lines.append("  endfacet")
    lines.append("endsolid probe_box")
    with open(path, "w", encoding="ascii", newline="\n") as f:
        f.write("\n".join(lines) + "\n")
    return os.path.getsize(path)


if not os.path.isdir(OUT):
    os.makedirs(OUT)
sz = write_box_stl(STL, 100.0, 60.0, 20.0)
print(f"生成的 STL: {STL}  {sz} 字节")
print(f"STEP     : {STEP}  存在={os.path.exists(STEP)}")
print()

pythoncom.CoInitialize()
sw = win32.Dispatch("SldWorks.Application")


def byref_i4(v=0):
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, v)


def try_open(path, doc_type, label):
    e, w = byref_i4(0), byref_i4(0)
    try:
        d = sw.OpenDoc6(path, doc_type, 0, "", e, w)
    except Exception as ex:
        print(f"{label:12s} EXC {ex}")
        return None
    print(f"{label:12s} doc={'OK' if d is not None else 'None':5s} "
          f"errors=0x{e.value:X}  warnings={w.value}")
    if d is not None:
        try:
            print(f"{'':12s}   title={d.GetTitle!r}")
            b = d.GetPartBox(True)
            if b and len(b) >= 6:
                print(f"{'':12s}   bbox(mm)= "
                      f"{(b[3]-b[0])/0.001:.1f} x "
                      f"{(b[4]-b[1])/0.001:.1f} x "
                      f"{(b[5]-b[2])/0.001:.1f}")
        except Exception as ex:
            print(f"{'':12s}   检查失败: {ex}")
    return d


print("=== 对照组 ===")
try_open(STL, 1, "STL (零件)")
try_open(STEP, 1, "STEP(零件)")
