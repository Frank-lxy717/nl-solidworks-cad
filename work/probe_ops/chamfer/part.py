# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-chamfer"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad
    from simplecadapi import ql


@app.cell
def _():
    box = scad.make_box_rsolid(width=20.0, height=20.0, depth=20.0,
                               bottom_face_center=(0.0, 0.0, 0.0))
    edges = ql.edges().resolve(box)
    body = scad.chamfer_rsolid(solid=box, edges=edges, distance=2.0)
    v = body.get_volume()
    print("VOL %.6f" % v)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-chamfer", body=body, name="C2 全棱倒角",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
