import struct
import math

import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from mpl_toolkits.mplot3d.art3d import Poly3DCollection

STL = r"E:\CAD建模\work\bookshelf\out\part.stl"
OUT3D = r"E:\CAD建模\work\bookshelf\out\preview_3d.png"
OUT2D = r"E:\CAD建模\work\bookshelf\out\preview_views.png"

tris = []
with open(STL, "rb") as f:
    f.read(80)
    n = struct.unpack("<I", f.read(4))[0]
    for _ in range(n):
        v = struct.unpack("<12fH", f.read(50))
        tris.append([(v[3 + k * 3], v[4 + k * 3], v[5 + k * 3]) for k in range(3)])
T = np.array(tris, dtype=float)
pts = T.reshape(-1, 3)
mn, mx = pts.min(axis=0), pts.max(axis=0)
size = mx - mn


def feature_edges(T, deg=25.0, nd=2):
    acc = {}
    for t in T:
        v = [np.array(q, dtype=float) for q in t]
        nrm = np.cross(v[1] - v[0], v[2] - v[0])
        ln = np.linalg.norm(nrm)
        nrm = nrm / ln if ln > 1e-12 else np.array([0.0, 0.0, 0.0])
        for i in range(3):
            a = tuple(round(float(c), nd) for c in v[i])
            b = tuple(round(float(c), nd) for c in v[(i + 1) % 3])
            acc.setdefault(tuple(sorted((a, b))), []).append(nrm)
    cos_thr = math.cos(math.radians(deg))
    out = []
    for key, normals in acc.items():
        if len(normals) == 1:
            out.append(key)
            continue
        sharp = False
        for i in range(len(normals)):
            for j in range(i + 1, len(normals)):
                if float(np.dot(normals[i], normals[j])) < cos_thr:
                    sharp = True
                    break
            if sharp:
                break
        if sharp:
            out.append(key)
    return out


E = feature_edges(T)
print("triangles:", len(T), " feature edges:", len(E))

# ---------- 3D ----------
fig = plt.figure(figsize=(9, 10), dpi=120)
ax = fig.add_subplot(111, projection="3d")
# 只画线框：matplotlib 的深度排序对付背板遮挡不可靠，填充会把内部全挡住
for (a, b) in E:
    ax.plot([a[0], b[0]], [a[1], b[1]], [a[2], b[2]],
            color="#2f3b4a", linewidth=1.1, solid_capstyle="round")
ax.set_xlim(mn[0], mx[0]); ax.set_ylim(mn[1], mx[1]); ax.set_zlim(mn[2], mx[2])
ax.set_box_aspect((size[0], size[1], size[2]))
ax.view_init(elev=14, azim=-72)
ax.set_xlabel("X (mm)", fontsize=9)
ax.set_ylabel("Y (mm)", fontsize=9)
ax.set_zlabel("Z (mm)", fontsize=9)
ax.set_title("Bookshelf  |  800 x 300 x 1800 mm", fontsize=13, pad=18)
ax.tick_params(labelsize=7)
ax.grid(False)
for axis in (ax.xaxis, ax.yaxis, ax.zaxis):
    axis.pane.fill = False
    axis.pane.set_edgecolor((1, 1, 1, 0))
plt.tight_layout()
plt.savefig(OUT3D, bbox_inches="tight", facecolor="white")
plt.close(fig)
print("saved", OUT3D)

# ---------- 三视图 ----------
fig, axes = plt.subplots(1, 3, figsize=(16, 7), dpi=120)
views = [("Top (XY)", 0, 1, axes[0]),
         ("Front (XZ)", 0, 2, axes[1]),
         ("Side (YZ)", 1, 2, axes[2])]
for title, i, j, ax in views:
    for (a, b) in E:
        ax.plot([a[i], b[i]], [a[j], b[j]], color="#2f3b4a", linewidth=0.9)
    ax.set_aspect("equal")
    ax.set_title(title, fontsize=12)
    ax.grid(True, linestyle=":", alpha=0.4)
    ax.set_xlabel("XYZ"[i] + " (mm)", fontsize=9)
    ax.set_ylabel("XYZ"[j] + " (mm)", fontsize=9)
    ax.tick_params(labelsize=8)
fig.suptitle("Bookshelf 800 x 300 x 1800 - orthographic outline", fontsize=14)
plt.tight_layout()
plt.savefig(OUT2D, bbox_inches="tight", facecolor="white")
plt.close(fig)
print("saved", OUT2D)
