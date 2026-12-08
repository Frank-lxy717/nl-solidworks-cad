# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-sweep-edges"
# revision = "1.0.0"
# ///
"""探针 4（决定性）：扫掠，但路径用**显式边**构造，不用 sketch。

u_link 里唯一踩到红线的是 common.py 的 u_path_wire()：
它用 make_sketch_rsketch + add_point/add_line/add_arc + constrain_*_rsketch
来画 U 形路径，而 SolidWorks 后端白名单里一个 sketch 操作都没有。

本探针把同一条 U 路径改用 make_segment_redge + make_three_point_arc_redge
直接拼 wire，规范全部落在 _GEOMETRY_OPS 白名单内。
若导出成功 -> 边界是"操作图含 sketch 节点"，且此路可通。
"""

import marimo

app = marimo.App()

with app.setup:
    import math

    import simplecadapi as scad

    R = 30.0       # 底部圆弧半径
    TOP = 80.0     # 臂顶
    C45 = math.cos(math.pi / 4.0)


@app.cell
def _():
    def arc(cy: float, cz: float, sy: float, sz: float):
        return scad.make_three_point_arc_redge(
            start=(-R + sy * 0, cy + sy * R, 0.0),
            middle=(-R + sy * 0, cy + sy * R * C45, sz * R * C45),
            end=(cy, cy, 0.0),
        )

    # U 路径（XY 平面，开口 +Y）：左臂下行 -> 底部半圆(-X 到 +X) -> 右臂上行
    # 圆心 (0, R)；左臂 x=-R，右臂 x=+R
    bottom_left = scad.make_three_point_arc_redge(
        start=(-R, R, 0.0),
        middle=(-R * C45, R - R * C45, 0.0),
        end=(0.0, 0.0, 0.0),
    )
    bottom_right = scad.make_three_point_arc_redge(
        start=(0.0, 0.0, 0.0),
        middle=(R * C45, R - R * C45, 0.0),
        end=(R, R, 0.0),
    )
    path = scad.make_wire_from_edges_rwire(edges=[
        scad.make_segment_redge(start=(-R, TOP, 0.0), end=(-R, R, 0.0)),
        bottom_left,
        bottom_right,
        scad.make_segment_redge(start=(R, R, 0.0), end=(R, TOP, 0.0)),
    ])
    return (path,)


@app.cell
def _(path):
    profile = scad.make_face_from_wire_rface(
        scad.make_wire_from_edges_rwire(edges=[
            scad.make_circle_redge(center=(-R, TOP, 0.0), radius=6.0, normal=(0.0, -1.0, 0.0))
        ]),
        normal=(0.0, -1.0, 0.0),
    )
    rod = scad.sweep_rsolid(profile=profile, path=path)
    return (rod,)


@app.cell
def _(rod):
    part = scad.make_part_rpart(
        part_id="probe-sweep-edges",
        body=rod,
        name="Sweep along explicit-edge U path",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
