import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle

OUT = r"E:\CAD建模\work\bookshelf\out\front_explained.png"

W, H = 800.0, 1800.0
t_side, t_top, t_div = 20.0, 20.0, 20.0
DIVS = (445.0, 890.0, 1335.0)

fig, ax = plt.subplots(figsize=(9, 13), dpi=120)

# 背板：铺满整个外形（从正面透过开口看到的就是它）
ax.add_patch(Rectangle((-W/2, 0), W, H, facecolor="#eef1f4",
                       edgecolor="none", zorder=0))

# 侧板：左 x[-400,-380]，右 x[380,400]
ax.add_patch(Rectangle((-W/2, 0), t_side, H,
                       facecolor="#8fa8c8", edgecolor="#2f3b4a", lw=1.0, zorder=3))
ax.add_patch(Rectangle((W/2 - t_side, 0), t_side, H,
                       facecolor="#8fa8c8", edgecolor="#2f3b4a", lw=1.0, zorder=3))

# 顶板 / 底板：x[-390,390]，与侧板各重叠 10
for y0 in (0.0, H - t_top):
    ax.add_patch(Rectangle((-W/2 + t_side/2, y0), W - t_side, t_top,
                           facecolor="#b9c8dd", edgecolor="#2f3b4a", lw=1.0, zorder=3))

# 隔板
for y0 in DIVS:
    ax.add_patch(Rectangle((-W/2 + t_side/2, y0), W - t_side, t_div,
                           facecolor="#b9c8dd", edgecolor="#2f3b4a", lw=1.0, zorder=3))

# 外框
ax.add_patch(Rectangle((-W/2, 0), W, H, fill=False,
                       edgecolor="#1a2028", lw=1.8, zorder=4))

# 标注：统一放右侧，垂直错开
labels = [
    (H - t_top/2,      "顶板 20mm  y 1780~1800"),
    (DIVS[2] + t_div/2, "隔板3  y 1335~1355"),
    (DIVS[1] + t_div/2, "隔板2  y 890~910"),
    (DIVS[0] + t_div/2, "隔板1  y 445~465"),
    (t_top/2,          "底板 20mm  y 0~20"),
]
for y, text in labels:
    ax.annotate(text, xy=(W/2 - 30, y), xytext=(W/2 + 70, y),
                fontsize=9, va="center", ha="left",
                arrowprops=dict(arrowstyle="-", color="#7a8698", lw=0.7))

# 侧板与背板说明，放在空白处
ax.annotate("侧板 20mm", xy=(-W/2 + t_side/2, 1250),
            xytext=(-W/2 - 150, 1250), fontsize=9, va="center", ha="left",
            arrowprops=dict(arrowstyle="-", color="#7a8698", lw=0.7))
ax.annotate("开口后面是背板\n（浅灰填充）", xy=(0, 1600),
            xytext=(-W/2 - 150, 1600), fontsize=9, va="center", ha="left",
            arrowprops=dict(arrowstyle="-", color="#7a8698", lw=0.7))

ax.set_xlim(-W/2 - 260, W/2 + 260)
ax.set_ylim(-40, H + 40)
ax.set_aspect("equal")
ax.axis("off")
ax.set_title("主视图（从正面看）", fontsize=14, pad=16)

plt.tight_layout()
plt.savefig(OUT, bbox_inches="tight", facecolor="white")
print("saved", OUT)
