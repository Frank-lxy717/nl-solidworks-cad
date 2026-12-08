# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-shell"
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
    faces = ql.faces().resolve(box)
    top = max(faces, key=lambda f: f.get_center().z)
    body = scad.shell_rsolid(solid=box, faces_to_remove=[top], thickness=2.0)
    v = body.get_volume()
    print("VOL %.6f" % v)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-shell", body=body, name="2mm 抽壳（去顶面）",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
