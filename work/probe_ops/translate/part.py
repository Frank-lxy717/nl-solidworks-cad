# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-translate"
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
    body = scad.translate_shape(box, (100.0, 0.0, 0.0))
    v = body.get_volume()
    print("VOL %.6f" % v)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-translate", body=body, name="方块平移 +100 x",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
