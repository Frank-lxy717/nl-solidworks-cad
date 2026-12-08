# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-helix2"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad
    from simplecadapi import ql


@app.cell
def _():
    import math
    R, pitch = 5.0, 10.0
    n = (0.0, R, pitch / (2.0 * math.pi))
    ln = math.sqrt(sum(v * v for v in n))
    n = tuple(v / ln for v in n)
    he = scad.make_helix_redge(pitch=pitch, height=20.0, radius=R)
    hw = scad.make_wire_from_edges_rwire(edges=[he])
    pe = scad.make_circle_redge(center=(R, 0.0, 0.0), radius=1.0, normal=n)
    pw = scad.make_wire_from_edges_rwire(edges=[pe])
    face = scad.make_face_from_wire_rface(wire=pw, normal=n)
    body = scad.sweep_rsolid(profile=face, path=hw, is_frenet=True)
    v = body.get_volume()
    print("VOL %.6f" % v)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-helix2", body=body, name="螺旋扫掠 Frenet",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
