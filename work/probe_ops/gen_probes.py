# -*- coding: utf-8 -*-
"""生成 8 个算子探针 notebook。"""
import io, os

ROOT = r"E:\CAD建模\work\probe_ops"

CASES = {
"chamfer": ("C2 全棱倒角",
'''    box = scad.make_box_rsolid(width=20.0, height=20.0, depth=20.0,
                               bottom_face_center=(0.0, 0.0, 0.0))
    edges = ql.edges().resolve(box)
    body = scad.chamfer_rsolid(solid=box, edges=edges, distance=2.0)'''),

"shell": ("2mm 抽壳（去顶面）",
'''    box = scad.make_box_rsolid(width=20.0, height=20.0, depth=20.0,
                               bottom_face_center=(0.0, 0.0, 0.0))
    faces = ql.faces().resolve(box)
    top = max(faces, key=lambda f: f.get_center().z)
    body = scad.shell_rsolid(solid=box, faces_to_remove=[top], thickness=2.0)'''),

"sweep": ("r5 圆沿 20 直线扫掠",
'''    prof = scad.make_circle_redge(center=(0.0, 0.0, 0.0), radius=5.0, normal=(0.0, 0.0, 1.0))
    pw = scad.make_wire_from_edges_rwire(edges=[prof])
    face = scad.make_face_from_wire_rface(wire=pw, normal=(0.0, 0.0, 1.0))
    path = scad.make_wire_from_edges_rwire(
        edges=[scad.make_line_redge(start=(0.0, 0.0, 0.0), end=(0.0, 0.0, 20.0))])
    body = scad.sweep_rsolid(profile=face, path=path)'''),

"loft": ("10x10 方 -> 20x20 方 放样",
'''    def sq(n, z):
        h = n / 2.0
        pts = [(-h, -h, z), (h, -h, z), (h, h, z), (-h, h, z)]
        es = [scad.make_line_redge(start=pts[i], end=pts[(i + 1) % 4]) for i in range(4)]
        return scad.make_wire_from_edges_rwire(edges=es)

    body = scad.loft_rsolid(profiles=[sq(10.0, 0.0), sq(20.0, 20.0)])'''),

"helix": ("r1 圆沿螺旋线扫掠",
'''    import math
    R, pitch = 5.0, 10.0
    n = (0.0, R, pitch / (2.0 * math.pi))
    ln = math.sqrt(sum(v * v for v in n))
    n = tuple(v / ln for v in n)
    he = scad.make_helix_redge(pitch=pitch, height=20.0, radius=R)
    hw = scad.make_wire_from_edges_rwire(edges=[he])
    pe = scad.make_circle_redge(center=(R, 0.0, 0.0), radius=1.0, normal=n)
    pw = scad.make_wire_from_edges_rwire(edges=[pe])
    face = scad.make_face_from_wire_rface(wire=pw, normal=n)
    body = scad.sweep_rsolid(profile=face, path=hw)'''),

"translate": ("方块平移 +100 x",
'''    box = scad.make_box_rsolid(width=20.0, height=20.0, depth=20.0,
                               bottom_face_center=(0.0, 0.0, 0.0))
    body = scad.translate_shape(box, (100.0, 0.0, 0.0))'''),

"rotate": ("方块绕 z 转 45 度",
'''    box = scad.make_box_rsolid(width=20.0, height=20.0, depth=20.0,
                               bottom_face_center=(0.0, 0.0, 0.0))
    body = scad.rotate_shape(box, 45.0, axis=(0.0, 0.0, 1.0), origin=(0.0, 0.0, 0.0))'''),

"mirror": ("方块关于 x=100 镜像",
'''    box = scad.make_box_rsolid(width=20.0, height=20.0, depth=20.0,
                               bottom_face_center=(0.0, 0.0, 0.0))
    body = scad.mirror_shape(box, (100.0, 0.0, 0.0), (1.0, 0.0, 0.0))'''),
}

TPL = '''# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-{name}"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad
    from simplecadapi import ql


@app.cell
def _():
{body}
    v = body.get_volume()
    print("VOL %.6f" % v)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="probe-{name}", body=body, name="{title}",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
'''

for name, (title, body) in CASES.items():
    d = os.path.join(ROOT, name)
    os.makedirs(os.path.join(d, "pkg"), exist_ok=True)
    os.makedirs(os.path.join(d, "out"), exist_ok=True)
    txt = TPL.format(name=name, title=title, body=body)
    io.open(os.path.join(d, "part.py"), "w", encoding="utf-8", newline="\n").write(txt)
    print("wrote", os.path.join(d, "part.py"))
