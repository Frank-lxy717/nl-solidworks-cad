# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "bookshelf"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad


@app.cell
def _():
    # 外形 800(W) x 300(D) x 1800(H)，Z 轴向上，原点在底面中心
    # 侧板厚 20，顶/底板厚 20，背板厚 10，隔板厚 20

    # 左/右侧板：x[-400,-380] / x[380,400]，y[-150,150]，z[0,1800]
    # bottom_face_center = (x 中心, y 中心, 底面 z)
    sides = [
        scad.make_box_rsolid(
            width=20.0, height=300.0, depth=1800.0,
            bottom_face_center=(sx * 390.0, 0.0, 0.0),
        )
        for sx in (-1, 1)
    ]

    # 底板 x[-390,390]（与侧板各重叠 10mm），z[0,20]
    bottom = scad.make_box_rsolid(
        width=780.0, height=300.0, depth=20.0,
        bottom_face_center=(0.0, 0.0, 0.0),
    )

    # 顶板 z[1780,1800]
    top = scad.make_box_rsolid(
        width=780.0, height=300.0, depth=20.0,
        bottom_face_center=(0.0, 0.0, 1780.0),
    )

    # 背板 y[140,150]（与底板/顶板重叠 10mm），整高
    back = scad.make_box_rsolid(
        width=800.0, height=10.0, depth=1800.0,
        bottom_face_center=(0.0, 145.0, 0.0),
    )

    # 三块隔板：内部净高 1760 = 4x425 + 3x20
    # z 起点 445 / 890 / 1335，厚 20
    # x[-390,390] 与侧板重叠 10mm；y[-150,145] 与背板重叠 5mm
    dividers = [
        scad.make_box_rsolid(
            width=780.0, height=295.0, depth=20.0,
            bottom_face_center=(0.0, -2.5, z),
        )
        for z in (445.0, 890.0, 1335.0)
    ]

    body = scad.union_rsolid(*sides, bottom, top, back, *dividers)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="bookshelf", body=body, name="四层书架",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
