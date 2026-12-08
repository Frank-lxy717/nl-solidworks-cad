# -*- coding: utf-8 -*-
"""Render an STL as three shaded orthographic views.

Written for the report: readers who have never opened a CAD program should be
able to see what the part looks like. No CAD kernel is involved -- the STL is
just a triangle soup, so we parse it, shade each triangle with a fixed light,
and paint them back-to-front.

    python render_stl.py part.stl out.png
"""

import struct
import sys

import numpy as np
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.collections import PolyCollection


def read_stl(path):
    with open(path, "rb") as fh:
        data = fh.read()
    # Binary STL: 80-byte header, uint32 count, then 50 bytes per triangle.
    # ASCII STL also starts with "solid", so go by the size arithmetic.
    if len(data) >= 84:
        n = struct.unpack("<I", data[80:84])[0]
        if len(data) == 84 + 50 * n:
            tris = np.empty((n, 3, 3), dtype=np.float64)
            for i in range(n):
                off = 84 + 50 * i + 12  # skip the per-facet normal
                vals = struct.unpack("<9f", data[off:off + 36])
                tris[i] = np.array(vals, dtype=np.float64).reshape(3, 3)
            return tris
    # Fallback: ASCII
    verts = []
    for line in data.decode("ascii", "ignore").splitlines():
        parts = line.split()
        if len(parts) == 4 and parts[0] == "vertex":
            verts.append([float(v) for v in parts[1:]])
    return np.array(verts, dtype=np.float64).reshape(-1, 3, 3)


def unit(v):
    n = np.linalg.norm(v)
    return v / n if n else v


def view_axes(direction):
    """Return (right, up) screen axes for a camera looking along -direction."""
    d = unit(np.asarray(direction, dtype=float))
    world_up = np.array([0.0, 1.0, 0.0])
    if abs(np.dot(d, world_up)) > 0.95:
        world_up = np.array([0.0, 0.0, 1.0])
    right = unit(np.cross(world_up, d))
    up = unit(np.cross(d, right))
    return right, up, d


def draw(ax, tris, direction, title, base=(0.62, 0.68, 0.76)):
    right, up, d = view_axes(direction)
    pts = tris.reshape(-1, 3)
    xy = np.column_stack((pts @ right, pts @ up)).reshape(-1, 3, 2)

    # Face normals; light from just above and to the front-right of the camera.
    n = np.cross(tris[:, 1] - tris[:, 0], tris[:, 2] - tris[:, 0])
    ln = np.linalg.norm(n, axis=1)
    ln[ln == 0] = 1.0
    n = n / ln[:, None]
    light = unit(np.array([0.45, 0.75, 0.55]) + d * 0.6)
    lam = np.clip(n @ light, 0.0, 1.0)
    shade = 0.30 + 0.70 * lam

    # Painter's algorithm: draw the far triangles first.
    depth = -(tris.mean(axis=1) @ d)
    order = np.argsort(depth)

    colors = np.clip(np.array(base)[None, :] * shade[:, None], 0.0, 1.0)
    polys = PolyCollection(xy[order], facecolors=colors[order],
                           edgecolors="none", antialiased=False)
    ax.add_collection(polys)

    allxy = xy.reshape(-1, 2)
    lo, hi = allxy.min(axis=0), allxy.max(axis=0)
    pad = 0.08 * max(hi - lo)
    ax.set_xlim(lo[0] - pad, hi[0] + pad)
    ax.set_ylim(lo[1] - pad, hi[1] + pad)
    ax.set_aspect("equal")
    ax.set_axis_off()
    ax.set_title(title, fontsize=10, color="#333333")


def main():
    src, dst = sys.argv[1], sys.argv[2]
    tris = read_stl(src)
    print(f"triangles: {len(tris)}")
    lo = tris.reshape(-1, 3).min(axis=0)
    hi = tris.reshape(-1, 3).max(axis=0)
    print(f"bbox mm: {(hi - lo).round(3)}")

    fig, axes = plt.subplots(1, 3, figsize=(15, 5), facecolor="white")
    draw(axes[0], tris, (-1.0, -0.85, 1.0), "Isometric")
    draw(axes[1], tris, (0.0, 0.0, -1.0), "Front (looking along -Z)")
    draw(axes[2], tris, (0.0, -1.0, 0.0), "Top (looking down -Y)")
    fig.tight_layout()
    fig.savefig(dst, dpi=170, facecolor="white")
    print("saved:", dst)


if __name__ == "__main__":
    main()
