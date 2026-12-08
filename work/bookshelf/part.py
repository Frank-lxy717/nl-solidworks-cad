# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "bookshelf"
# revision = "2.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad


@app.cell
def _():
    # Y-up 建模，匹配 SolidWorks 默认坐标系（Y 朝上）
    # 外形 800(宽 x) x 1800(高 y) x 300(深 z)，原点在底面中心
    #
    # make_box_rsolid(width, height, depth, bottom_face_center)
    #   width  -> x 向，中心对称
    #   height -> y 向，中心对称
    #   depth  -> z 向，从 center 的 z 开始向 +z 长
    #
    # 各盒子区间（y=高度，z=深度，+z 朝观察者）：
    #   侧板  x[-400,-380]/[380,400]  y[0,1800]  z[-150,150]
    #   底板  x[-390,390]             y[0,20]    z[-145,150]
    #   顶板  x[-390,390]             y[1780,1800] z[-145,150]
    #   背板  x[-400,400]             y[0,1800]  z[-150,-140]
    #   隔板  x[-390,390]             y[445/890/1335 +20] z[-145,150]

    # 侧板：y 顶到 1790，留 10mm 插进顶板（顶板盖住侧板顶面）
    sides = [
        scad.make_box_rsolid(
            width=20.0, height=1790.0, depth=300.0,
            bottom_face_center=(sx * 390.0, 895.0, -150.0),
        )
        for sx in (-1, 1)
    ]

    bottom = scad.make_box_rsolid(
        width=780.0, height=20.0, depth=295.0,
        bottom_face_center=(0.0, 10.0, -145.0),
    )

    # 顶板：整宽 800 盖住两侧板，y[1780,1800]
    # 这样主视图顶部是一整块木板，不会看着像开口顶到边
    top = scad.make_box_rsolid(
        width=800.0, height=20.0, depth=300.0,
        bottom_face_center=(0.0, 1790.0, -150.0),
    )

    # 背板：z[-150,-140]，与侧板重叠 10、与底板/隔板重叠 5
    back = scad.make_box_rsolid(
        width=800.0, height=1800.0, depth=10.0,
        bottom_face_center=(0.0, 900.0, -150.0),
    )

    # 三块隔板：内部净高 1760 = 4x425 + 3x20
    dividers = [
        scad.make_box_rsolid(
            width=780.0, height=20.0, depth=295.0,
            bottom_face_center=(0.0, y0 + 10.0, -145.0),
        )
        for y0 in (445.0, 890.0, 1335.0)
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
