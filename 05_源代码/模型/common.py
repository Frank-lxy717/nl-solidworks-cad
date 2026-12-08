"""u_link_motor_mount: 上件与下壳共用的几何工具。

两件都从同一根 U 形扫掠杆切出，也共用剖分大盒与圆角矩形棱柱刀具。
这些函数只做几何，在调用它的 notebook cell 里记录特征。
"""

from __future__ import annotations

import math

import simplecadapi as scad

from dimensions import ULinkDimensions


def u_path_wire(dims: ULinkDimensions) -> scad.Wire:
    """U 路径：5 段显式边直接拼成开放 wire（不经草图）。

    历史：原实现用 make_sketch_rsketch + add_point/add_line/add_arc +
    18 条 constrain_*_rsketch 画约束草图再提升。几何等价（同一组切点、
    同一 r_corner），但 CADIR 的 SolidWorks 后端白名单里没有任何 sketch
    算子，预检会从结果节点走完整依赖闭包，整模型被拒。
    改用显式边后每个算子都落在 _GEOMETRY_OPS 内，切线连续由构造保证
    （圆弧端点在臂/底段端点上，圆心在拐角切点连线的交点），不靠求解器。
    """
    l, d, r_c = dims.L, dims.D, dims.r_corner
    xl, xr = -l / 2.0, l / 2.0
    c45 = math.cos(math.pi / 4.0)

    def corner(cx: float, cy: float, start: tuple, end: tuple):
        """圆心 (cx,cy)、半径 r_c 的四分之一圆弧；起点向量绕 CCW 转 45° 得中点。"""
        dx, dy = start[0] - cx, start[1] - cy
        mid = (cx + (dx - dy) * c45, cy + (dx + dy) * c45, 0.0)
        return scad.make_three_point_arc_redge(
            start=(start[0], start[1], 0.0), middle=mid, end=(end[0], end[1], 0.0))

    return scad.make_wire_from_edges_rwire(edges=[
        # 左臂：自上而下
        scad.make_segment_redge(start=(xl, d, 0.0), end=(xl, r_c, 0.0)),
        # 左拐角：圆心 (xl+r_c, r_c)，从 180° 到 270°
        corner(xl + r_c, r_c, (xl, r_c), (xl + r_c, 0.0)),
        # 底部直段
        scad.make_segment_redge(start=(xl + r_c, 0.0, 0.0), end=(xr - r_c, 0.0, 0.0)),
        # 右拐角：圆心 (xr-r_c, r_c)，从 270° 到 360°
        corner(xr - r_c, r_c, (xr - r_c, 0.0), (xr, r_c)),
        # 右臂：自下而上
        scad.make_segment_redge(start=(xr, r_c, 0.0), end=(xr, d, 0.0)),
    ])


def _swept_circle(dims: ULinkDimensions, radius: float) -> scad.Solid:
    """半径 *radius* 的圆截面沿 U 路径扫掠（端盖平面在 y=D）。

    截面走 circle edge → wire → face，而非 make_circle_rface：
    后者不在 SolidWorks 后端的算子白名单内。
    """
    center = (-dims.L / 2.0, dims.D, 0.0)
    normal = (0.0, -1.0, 0.0)
    profile = scad.make_face_from_wire_rface(
        scad.make_wire_from_edges_rwire(edges=[
            scad.make_circle_redge(center=center, radius=radius, normal=normal)
        ]),
        normal=normal,
    )
    return scad.sweep_rsolid(profile=profile, path=u_path_wire(dims))


def sweep_u_rod(dims: ULinkDimensions) -> scad.Solid:
    """U 形杆坯：圆截面 rod_d 沿 U 路径扫掠（开口 +Y）。"""
    rod = _swept_circle(dims, dims.r)
    scad.apply_tag(shape=rod, tag="role.u_rod")
    return rod


def sweep_eroded_rod(dims: ULinkDimensions) -> scad.Solid:
    """轮廓内偏移体：半径 r-wall_t 沿同一 U 路径扫掠。

    圆截面扫掠的内偏移 = 缩径扫掠，直段/圆弧段均精确——"贴合背板轮廓"的实现。
    """
    return _swept_circle(dims, dims.r - dims.wall_t)


def big_box(dims: ULinkDimensions, y_top: float, y_bot: float) -> scad.Solid:
    """y∈[y_bot, y_top] 的大包围盒（剖分/切带刀具）。

    纪律（s10 探针教训）：cut 盒在非剖分侧必须越界出杆料——盒顶停在臂盖区
    内部会触发内核布尔垃圾结果。
    """
    overshoot = 10.0
    return scad.make_box_rsolid(
        width=dims.L + 4.0 * dims.r + 2.0 * overshoot, height=y_top - y_bot,
        depth=2.0 * (dims.r + overshoot),
        bottom_face_center=(0.0, (y_top + y_bot) / 2.0, -(dims.r + overshoot)))


def rounded_rect_prism(x_lo: float, x_hi: float, y_lo: float, y_hi: float,
                       z_lo: float, z_hi: float, rr: float) -> scad.Solid:
    """y-z 平面圆角矩形沿 +x 拉伸（shell 走线口 / 电机槽走线窗共用刀具）。

    注: wire 画在 x_lo 处、extrude distance=x_hi-x_lo——**不要**再平移（S12b 事故：
    extrude 后再 translate(+x_lo) 双重平移使工具落空且 cut 静默跳过）。
    """
    c45 = math.cos(math.pi / 4)

    def arc(cy: float, cz: float, sy: float, sz: float) -> scad.Edge:
        return scad.make_three_point_arc_redge(
            start=(x_lo, cy + sy * rr, cz),
            middle=(x_lo, cy + sy * rr * c45, cz + sz * rr * c45),
            end=(x_lo, cy, cz + sz * rr))

    y0r, y1r, z0r, z1r = y_lo + rr, y_hi - rr, z_lo + rr, z_hi - rr
    wire = scad.make_wire_from_edges_rwire(edges=[
        scad.make_segment_redge(start=(x_lo, y_lo, z0r), end=(x_lo, y_lo, z1r)),
        arc(y0r, z1r, -1, 1),
        scad.make_segment_redge(start=(x_lo, y0r, z_hi), end=(x_lo, y1r, z_hi)),
        arc(y1r, z1r, 1, 1),
        scad.make_segment_redge(start=(x_lo, y_hi, z1r), end=(x_lo, y_hi, z0r)),
        arc(y1r, z0r, 1, -1),
        scad.make_segment_redge(start=(x_lo, y1r, z_lo), end=(x_lo, y0r, z_lo)),
        arc(y0r, z0r, -1, -1),
    ])
    face = scad.make_face_from_wire_rface(wire=wire)
    return scad.extrude_rsolid(profile=face, direction=(1.0, 0.0, 0.0), distance=x_hi - x_lo)
