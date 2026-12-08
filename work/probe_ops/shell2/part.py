# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-shell2"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad
    from simplecadapi import ql


@app.cell
def _():
    # 不对称尺寸，避免立方体 6 个面几何签名撞车
    box = scad.make_box_rsolid(width=40.0, height=30.0, depth=20.0,
                               bottom_face_center=(0.0, 0.0, 0.0))
    faces = ql.faces().resolve(box)
    for f in faces:
        c = f.get_center()
        print("FACE (%.1f, %.1f, %.1f) area=%.1f" % (c.x, c.y, c.z, f.get_area()))
    top = max(faces, key=lambda f: f.get_center().z)
    c = top.get_center()
    print("PICK top at (%.1f, %.1f, %.1f)" % (c.x, c.y, c.z))
    body = scad.shell_rsolid(solid=box, faces_to_remove=[top], thickness=2.0)
    v = body.get_volume()
    inner = (40 - 4) * (30 - 4) * (20 - 2)
    print("VOL %.6f  (theory %.6f)" % (v, 40 * 30 * 20 - inner))
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-shell2", body=body, name="不对称方块抽壳",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
