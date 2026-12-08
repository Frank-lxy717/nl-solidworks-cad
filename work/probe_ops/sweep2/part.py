# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-sweep2"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad
    from simplecadapi import ql


@app.cell
def _():
    # 路径在 XY 平面内（沿 +Y），截面在起点、法向 = 路径切向
    prof = scad.make_circle_redge(center=(0.0, 0.0, 0.0), radius=5.0, normal=(0.0, 1.0, 0.0))
    pw = scad.make_wire_from_edges_rwire(edges=[prof])
    face = scad.make_face_from_wire_rface(wire=pw, normal=(0.0, 1.0, 0.0))
    path = scad.make_wire_from_edges_rwire(
        edges=[scad.make_line_redge(start=(0.0, 0.0, 0.0), end=(0.0, 20.0, 0.0))])
    body = scad.sweep_rsolid(profile=face, path=path)
    v = body.get_volume()
    print("VOL %.6f (theory %.6f)" % (v, 3.141592653589793 * 25.0 * 20.0))
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-sweep2", body=body, name="平面路径扫掠",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
