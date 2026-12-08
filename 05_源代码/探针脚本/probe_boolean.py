# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-boolean"
# revision = "1.0.0"
# ///
"""探针 2：纯图元 + 布尔（box 减 cylinder），不含任何 sketch。

用来确认边界是不是仅仅"操作图里有 sketch 节点"。
"""

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad


@app.cell
def _():
    box = scad.make_box_rsolid(
        width=100.0, height=20.0, depth=60.0, bottom_face_center=(0.0, 0.0, 0.0)
    )
    hole = scad.make_cylinder_rsolid(
        radius=10.0, height=40.0, bottom_face_center=(0.0, 0.0, -10.0)
    )
    body = scad.cut_rsolid(box, hole)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-boolean",
        body=body,
        name="Primitive with boolean cut",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
