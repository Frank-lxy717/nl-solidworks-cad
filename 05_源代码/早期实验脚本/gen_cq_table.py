# -*- coding: utf-8 -*-
"""方案A 的正统路线：CadQuery 生成桌子 -> STEP。"""
import cadquery as cq
import os

OUT = r"C:\Users\user\nl-cad\out"
os.makedirs(OUT, exist_ok=True)

L, W, H, T, LG = 1200.0, 600.0, 750.0, 30.0, 60.0

top = cq.Workplane("XY").box(L, W, T).translate((0, 0, H - T / 2))

legs = None
for sx in (-1, 1):
    for sy in (-1, 1):
        lx = sx * (L / 2 - LG / 2)
        ly = sy * (W / 2 - LG / 2)
        leg = cq.Workplane("XY").box(LG, LG, H - T).translate((lx, ly, (H - T) / 2))
        legs = leg if legs is None else legs.union(leg)

table = top.union(legs)

step = os.path.join(OUT, "cq_table.step")
cq.exporters.export(table, step)
print("step:", step, os.path.getsize(step), "bytes")

bb = table.val().BoundingBox()
print("bbox: x %.1f..%.1f  y %.1f..%.1f  z %.1f..%.1f"
      % (bb.xmin, bb.xmax, bb.ymin, bb.ymax, bb.zmin, bb.zmax))

# 顺便导一个最简单的方块，用来做对照
box = cq.Workplane("XY").box(100, 60, 20)
bbox_path = os.path.join(OUT, "cq_box.step")
cq.exporters.export(box, bbox_path)
print("box:", bbox_path, os.path.getsize(bbox_path), "bytes")
