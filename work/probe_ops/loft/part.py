# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-loft"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad
    from simplecadapi import ql


@app.cell
def _():
    def sq(n, z):
        h = n / 2.0
        pts = [(-h, -h, z), (h, -h, z), (h, h, z), (-h, h, z)]
        es = [scad.make_line_redge(start=pts[i], end=pts[(i + 1) % 4]) for i in range(4)]
        return scad.make_wire_from_edges_rwire(edges=es)

    body = scad.loft_rsolid(profiles=[sq(10.0, 0.0), sq(20.0, 20.0)])
    v = body.get_volume()
    print("VOL %.6f" % v)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-loft", body=body, name="10x10 方 -> 20x20 方 放样",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
