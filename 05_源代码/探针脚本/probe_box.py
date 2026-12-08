# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "probe-box"
# revision = "1.0.0"
# ///
"""最小探针：单个图元 make_box_rsolid + make_part_rpart。

用途：判定 CADIR 的 SolidWorks 后端的能力边界到底在哪。
- 若本文件能导出 solidworks-script -> 边界是"操作图里含 sketch 节点"
- 若本文件也失败      -> 后端对任何真实模型都不可用
"""

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad


@app.cell
def _():
    box = scad.make_box_rsolid(
        width=100.0,
        height=20.0,
        depth=60.0,
        bottom_face_center=(0.0, 0.0, 0.0),
    )
    return (box,)


@app.cell
def _(box):
    part = scad.make_part_rpart(
        part_id="probe-box",
        body=box,
        name="Minimal primitive probe",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
