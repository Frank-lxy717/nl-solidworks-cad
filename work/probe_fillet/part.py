# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-fillet"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad
    from simplecadapi import ql


@app.cell
def _():
    # 20 x 20 x 20 方块，底面中心在原点 -> x,y in [-10,10], z in [0,20]
    box = scad.make_box_rsolid(
        width=20.0, height=20.0, depth=20.0,
        bottom_face_center=(0.0, 0.0, 0.0),
    )
    v0 = box.get_volume()
    edges = ql.edges().resolve(box)
    print("PRE  vol=%.6f  edges=%d" % (v0, len(edges)))
    return box, edges, v0


@app.cell
def _(box, edges, v0):
    body = scad.fillet_rsolid(solid=box, edges=edges, radius=2.0)
    v1 = body.get_volume()
    print("POST vol=%.6f  delta=%.6f" % (v1, v1 - v0))
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-fillet", body=body, name="圆角探针",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
