# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-extrude"
# revision = "1.0.0"
# ///
"""探针 3：用 wire/face 显式构造轮廓再拉伸。

涉及的每一个算子（make_segment_redge / make_wire_from_edges_rwire /
make_face_from_wire_rface / extrude_rsolid）都在 _GEOMETRY_OPS 白名单里。
u_link 的筋（gussets）走的就是这条路。若此探针被拒，白名单内部不自洽。
"""

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad


@app.cell
def _():
    # 三角形轮廓，法向 +z
    tri = scad.make_face_from_wire_rface(
        scad.make_wire_from_edges_rwire(
            edges=[
                scad.make_segment_redge(start=(0.0, 0.0, 0.0), end=(40.0, 0.0, 0.0)),
                scad.make_segment_redge(start=(40.0, 0.0, 0.0), end=(0.0, 30.0, 0.0)),
                scad.make_segment_redge(start=(0.0, 30.0, 0.0), end=(0.0, 0.0, 0.0)),
            ]
        )
    )
    rib = scad.extrude_rsolid(profile=tri, direction=(0.0, 0.0, 1.0), distance=8.0)
    return (rib,)


@app.cell
def _(rib):
    part = scad.make_part_rpart(
        part_id="probe-extrude",
        body=rib,
        name="Explicit wire/face extrude",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
