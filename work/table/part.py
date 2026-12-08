# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "desk-with-drawer"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad


@app.cell
def _():
    # 桌面：1200 x 700 x 30，z 720 ~ 750
    top = scad.make_box_rsolid(
        width=1200.0, height=700.0, depth=30.0,
        bottom_face_center=(0.0, 0.0, 720.0),
    )

    # 四条腿：50 x 50 x 725，z 0 ~ 725，故意比桌面底面高 5mm 插进去
    legs = [
        scad.make_box_rsolid(
            width=50.0, height=50.0, depth=725.0,
            bottom_face_center=(sx * 575.0, sy * 325.0, 0.0),
        )
        for sx in (-1, 1) for sy in (-1, 1)
    ]

    # 前围板：x -575 ~ 575，y -350 ~ -330，z 620 ~ 720
    # 注意 bottom_face_center 的 x/y 是几何中心，z 是底面
    apron = scad.make_box_rsolid(
        width=1150.0, height=20.0, depth=100.0,
        bottom_face_center=(0.0, -340.0, 620.0),
    )

    # 抽屉口：x -200 ~ 200，y -360 ~ -320（从前面穿透围板），z 640 ~ 700
    opening = scad.make_box_rsolid(
        width=400.0, height=40.0, depth=60.0,
        bottom_face_center=(0.0, -340.0, 640.0),
    )

    frame = scad.cut_rsolid(apron, opening)
    body = scad.union_rsolid(top, *legs, frame)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="desk-with-drawer", body=body, name="带抽屉口的桌子",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
