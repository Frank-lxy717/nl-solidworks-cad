import struct

import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Polygon as MPoly
from matplotlib.collections import PatchCollection

STL = r"E:\CAD建模\work\bookshelf\out\part.stl"
OUT = r"E:\CAD建模\work\bookshelf\out\front_composition.png"

tris = []
with open(STL, "rb") as f:
    f.read(80)
    n = struct.unpack("<I", f.read(4))[0]
    for _ in range(n):
        v = struct.unpack("<12fH", f.read(50))
        tris.append([(v[3 + k * 3], v[4 + k * 3], v[5 + k * 3]) for k in range(3)])
T = np.array(tris, dtype=float)

# 法向
def normal(t):
    v = [np.array(q) for q in t]
    n = np.cross(v[1] - v[0], v[2] - v[0])
    L = np.linalg.norm(n)
    return n / L if L > 1e-12 else np.zeros(3)

# 收集朝 +z 的面（正面可见），按 y 高度分类
front_faces = []
for t in T:
    nz = normal(t)[2]
    if nz > 0.9:                      # 朝观察者
        zc = float(t[:, 2].mean())
        yc = float(t[:, 1].mean())
        front_faces.append((zc, yc, t))

print("朝向 +z 的面:", len(front_faces))
zs = sorted({round(zc, 1) for zc, _, _ in front_faces})
print("这些面的 z 位置:", zs)

def classify(yc):
    if yc >= 1780: return ("顶板", "#c9d6e8")
    if yc <= 20:   return ("底板", "#c9d6e8")
    return ("隔板", "#c9d6e8")

# 前后两层：z=150（侧板/顶底板/隔板前缘）, z=-140（背板前表面，透过开口可见）
fig, axes = plt.subplots(1, 2, figsize=(12, 11), dpi=120)

for ax, target_z, title in ((axes[0], None, "正面可见的面（任意 z，按高度着色）"),
                            (axes[1], 150.0, "仅 z=150 的前缘面")):
    ax.set_aspect("equal")
    ax.set_title(title, fontsize=11)
    for zc, yc, t in front_faces:
        if target_z is not None and abs(zc - target_z) > 30:
            continue
        label, color = classify(yc)
        if abs(zc - 150) < 30:
            col = "#9fb8d4"          # 前缘（侧板/隔板/顶底板）
        else:
            col = "#e0e4e8"          # 背板（透过开口）
        poly = MPoly(t[:, [0, 1]], closed=True)
        ax.add_patch(plt.Polygon(t[:, [0, 1]], closed=True,
                                 facecolor=col, edgecolor="#2f3b4a", linewidth=0.7))
    ax.set_xlim(-420, 420); ax.set_ylim(-60, 1860)
    ax.set_xlabel("X (mm)"); ax.set_ylabel("Y (mm)")
    ax.grid(True, linestyle=":", alpha=0.3)

# 标出关键高度
for y, txt in ((0, "底板下 y=0"), (20, "底板上 y=20"),
               (445, "隔板1下"), (465, "隔板1上"),
               (890, "隔板2下"), (910, "隔板2上"),
               (1335, "隔板3下"), (1355, "隔板3上"),
               (1780, "顶板下 y=1780"), (1800, "顶板上 y=1800")):
    axes[0].axhline(y, color="#c0392b", linewidth=0.4, alpha=0.5)

fig.suptitle("Bookshelf - what the FRONT view is actually made of", fontsize=13)
plt.tight_layout()
plt.savefig(OUT, bbox_inches="tight", facecolor="white")
print("saved", OUT)
