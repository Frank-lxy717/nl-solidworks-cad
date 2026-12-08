# CAD_AGENT.md（v2 副本 · 已归档）

> **这个文件不再维护。** 它的改动已并入主文件 `CAD_AGENT.md`（2026-12-04 落地），
> 且主文件在此基础上又按 `07_GitHub对标与方案优化.md` 做了 M1–M10 的修正。
> 保留它只作为当时那次修订的记录；要照着做，请看 `CAD_AGENT.md`。

**给任意一个 Agent 读的单一文件。** 读完这份文件，你就能把一句中文零件描述，变成 SolidWorks 里的一个零件。

不需要本地大模型，不需要两次模型接力。你一个人把「听懂 → 定尺寸 → 写几何 → 跑」全做完。

---

## 0. 一句话流程

```
用户的中文
  ↓ ⓿ 环境自检：§1.2，全 PASS 才开工（一台机器做一次，换机器重做）
  ↓ ① 澄清：缺什么问什么
  ↓ ② 尺寸表：全部换成毫米，写死坐标
  ↓ ③ 写一个 marimo notebook（simplecadapi）
  ↓ ④ sca run     → .scadpkg
  ↓ ⑤ sca export  → solidworks 脚本
  ↓ ⑥ 跑脚本       → SLDPRT / STEP
  ↓ ⑦ 验收：包围盒 / 体积 / z 分层（§15），三项全过才算完
```

每一步都有验收条件，不满足就别往下走。

---

## 1. 环境：先自检，全 PASS 再动

**这一步不能跳。** 下面写的路径是本机的，换一台电脑一定不一样。每次开始干活前跑一遍 1.2 的脚本，哪一项 FAIL 就按 1.4 修。

### 1.1 需要什么

| 组件 | 要求 | 本机实际值 | 缺了会怎样 |
|---|---|---|---|
| Python | ≥3.10，建议 3.12 | 3.12.10 | 依赖装不上 |
| simplecadapi | 2.3.x | 2.3.0.post1 | 没有 `sca`，没有算子 |
| marimo | 随 simplecadapi 一起装 | 0.26.0 | notebook 跑不起来 |
| pywin32（`win32com`） | 必需 | 已装 | 连不上 SolidWorks |
| SolidWorks | 2025（API 33）或 2023（API 31） | 2025 | 出不了 SLDPRT |
| COM ProgID | `SldWorks.Application.33` | 已注册 | 脚本连不上 |

三个容易搞错的地方：

- **ProgID 是 `SldWorks.Application.33`，不是 `SolidWorks.Application`。** 大写 S 后面是小写 `ld`。写错了永远连不上，报的还是一句不说明问题的"无法创建对象"。
- **`.33` 是 API 主版本号，不是年份。** 2023→31，2025→33。SDK 的 `versions.py` 里只有这两项，2024 和 2022 都跑不了。
- **`sca` 不在 PATH 上。** 必须用绝对路径 `...\Scripts\sca.exe`，裸敲 `sca` 会走到别的 Python。

### 1.2 一键自检

整段复制到 PowerShell 跑。

```powershell
$bad = 0
function Chk([string]$name, [bool]$ok, [string]$detail) {
    if ($ok) { Write-Host ("PASS  {0,-14} {1}" -f $name, $detail) -ForegroundColor Green }
    else     { Write-Host ("FAIL  {0,-14} {1}" -f $name, $detail) -ForegroundColor Red; $script:bad = $script:bad + 1 }
}

$probe = @'
import importlib, sys
bad = False
for m in ['simplecadapi', 'marimo', 'win32com', 'pythoncom']:
    try:
        importlib.import_module(m)
    except Exception as e:
        print('NO  %s (%s)' % (m, type(e).__name__)); bad = True
    else:
        print('OK  %s' % m)
print('VERSION %d.%d' % sys.version_info[:2])
print('SOMEFAIL' if bad else 'ALLOK')
'@

# ① 找 python：逐个 import 验证，能全过的才算
#    光看文件存在不行：空 venv、只装了别的包的 venv 都会被选中，然后把后面全搞红。
$cands = @()
if ($env:CAD_PY) { $cands += $env:CAD_PY }
$cands += @("$env:USERPROFILE\nl-cad\.venv\Scripts\python.exe", "$PWD\.venv\Scripts\python.exe")
$g = Get-Command python -ErrorAction SilentlyContinue
if ($g) { $cands += $g.Source }

$py = $null; $sca = $null; $out = $null
foreach ($c in $cands) {
    if (-not (Test-Path $c)) { continue }
    $o = $probe | & $c -
    if (-not ($o -match '^NO ')) {
        $py = $c; $out = $o
        $s = Join-Path (Split-Path $c) "sca.exe"
        if (Test-Path $s) { $sca = $s }
        break
    }
    Write-Host ("     跳过 $c （缺包）") -ForegroundColor DarkGray
}

Chk "可用 python" ([bool]$py) "$py"
if ($py) {
    $out | Write-Host
    $ver = (($out | Where-Object { $_ -like "VERSION*" }) -replace "VERSION ", "").Trim()
    $p = $ver.Split(".")
    Chk "python>=3.10" (([int]$p[0] -eq 3) -and ([int]$p[1] -ge 10)) "$ver"
}
Chk "sca.exe" ([bool]$sca) "$sca"

# ④ SolidWorks 装在哪
$swDir = $null
try { $swDir = (Get-ItemProperty "HKLM:\SOFTWARE\SolidWorks\SOLIDWORKS 2025\Setup" -ErrorAction Stop)."SolidWorks Folder" } catch { }
Chk "SolidWorks 2025" ([bool]$swDir -and (Test-Path $swDir)) "$swDir"

# ⑤ COM 注册 —— 脚本能不能连上的关键
$prog = $null
foreach ($v in 31..40) {
    if (Test-Path "Registry::HKEY_CLASSES_ROOT\SldWorks.Application.$v") { $prog = "SldWorks.Application.$v"; break }
}
Chk "COM ProgID" ([bool]$prog) "$prog"
if ($prog -and $prog -ne "SldWorks.Application.33") {
    Write-Host "      注意：SDK 只支持 31(2023) / 33(2025)，这个号不在支持表里" -ForegroundColor Yellow
}

# ⑥ 能不能写文件
$tmp = Join-Path $env:TEMP "cad_selfcheck"
$wok = $false
try {
    New-Item -ItemType Directory -Force $tmp | Out-Null
    "x" | Out-File (Join-Path $tmp "w.txt") -Encoding utf8
    $wok = Test-Path (Join-Path $tmp "w.txt")
} catch { }
Chk "写权限" $wok "$tmp"

Write-Host ""
if ($bad -eq 0) { Write-Host "全部通过。后面 §8 直接用这两个变量：" -ForegroundColor Green }
else            { Write-Host "$bad 项失败，按 1.4 修完再继续。" -ForegroundColor Red }
Write-Host "  `$py  = $py"
Write-Host "  `$sca = $sca"
```

跑完 PASS 之后，`$py` 和 `$sca` 已经在你当前 PowerShell 会话里了，§8 可以直接用。

### 1.3 新机器从零装

```powershell
# 1. 装 Python 3.12（3.10 / 3.11 / 3.12 都行；别用 3.14，依赖未必有轮子）
# 2. 建 venv —— 不要装在全局 Python 里
cd <你放 venv 的地方>
python -m venv .venv

# 3. 装 SDK（会连带装 marimo / pywin32 / numpy / ezdxf 等）
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install simplecadapi

# 4. 装 SolidWorks（2025 或 2023），装完手动打开一次，关掉
# 5. 回来跑 1.2 的自检
```

另外两条只在换机器时才需要注意：

- **SolidWorks 必须和脚本在同一个桌面登录会话里。** 把脚本塞进 Windows 服务或计划任务，COM 连不上。
- **`HKLM:\SOFTWARE\SolidWorks\...` 里的安装目录可能是 `E:\` 这种非系统盘**，自检脚本是按注册表读的，不要按 `C:\Program Files` 硬找。

### 1.4 FAIL 了怎么修

| FAIL 项 | 原因 | 修法 |
|---|---|---|
| `可用 python` 是 FAIL | 没找到任何装了依赖的 Python | 按 1.3 建 venv 装 SDK，然后设 `$env:CAD_PY` 指向它 |
| 输出里有"跳过 …（缺包）" | 那个候选解释器没装 simplecadapi | 正常，脚本会自动找下一个；全跳过了才需要修 |
| `python>=3.10` | 版本太老 | 用 3.12 重建 venv |
| `sca.exe` | simplecadapi 没装好 | `<py> -m pip install simplecadapi`，确认 `...\Scripts\sca.exe` 出现 |
| `SolidWorks 2025` | 没装 / 装在别的年份 | 装 2025 或 2023 |
| `COM ProgID` | 没注册 | 手动打开一次 SolidWorks；还不行就是安装时没注册 COM，修复安装 |
| `写权限` | 目录只读 | 换到用户目录下 |

### 1.5 工作目录

自己建，不要在 `nl-cad\sca-ws` 里改东西：

```
<work>/
  part.py          ← 你写的
  pkg/part.scadpkg ← sca run 产出
  out/             ← sca export 产出
```

---

## 2. 第①步：把话说清楚

用户给的描述通常缺尺寸。你的任务是**问最少的、只为几何服务的问题**。

### 必须问的

- 决定外形尺寸的数（长、宽、高、直径）→ 没给就问
- 决定内部结构的数（孔径、壁厚、槽宽）→ 没给就问
- 数量（几个孔、几条腿、几个抽屉）→ 没给就问
- 位置关系（同心？四角？居中？）→ 没给就问

### 不用问的

- 倒角、圆角、表面粗糙度 → 这条流水线做不了（见 §10）
- 材料、颜色、质量 → 和几何无关
- 用户已经用常识说清楚的（"四条腿的桌子"就是四条腿）

### 规则

1. 一次最多问 5 条，编号列出，然后**停下来等回答**。
2. 不要自己编一个数然后继续。编出来的尺寸不会被发现，会建出一个错的零件。
3. 用户说"你看着办 / 你自己决定"的时候，可以**直接执行**，不必再等一轮确认；
   但回复里必须列出完整尺寸表，让人一眼看出你替他定了什么。
   他随后如果说"改一下"，改的是那张表里的数，不是重新问一遍。

### 例

> 用户：做一个带抽屉的桌子。

你要问的是：

```
1. 桌面长 × 宽 × 厚？（比如 1200 × 700 × 30）
2. 总高？（比如 750）
3. 腿的截面和位置？（比如 50×50，四角）
4. 抽屉几个、开口多大？
5. 抽屉是做成能抽出来的独立件，还是只留一个洞？
```

---

## 3. 第②步：尺寸表

把用户回答里的每个数抄成一张表，**写进你的回复里**（不是写进代码注释里）。这张表是你后面所有数字的唯一来源。

| 名称 | 原值 | 原单位 | 毫米 | 用途 |
|---|---|---|---|---|
| 桌面长 | 1200 | mm | 1200 | 桌面 x |
| 桌面宽 | 70 | cm | 700 | 桌面 y |
| 总高 | 750 | mm | 750 | z 方向总高 |
| 孔径 | 5 | cm | 50 | 通孔直径 |

### 硬规则

- **一律毫米。** 10cm 写 100，不是 10。`1m` 写 1000。
- **直径不是半径。** 表里可以写直径，写进代码时除以 2。方向不能反。
- **不要有第二次换算。** 表之外的任何地方都不许再乘除 1000。
- **没给的数不出现。** 表里没有的行，代码里也不许有。

### 关系单独记

有些词不是数字，但决定几何，必须单独列出来：

| 关系词 | 几何含义 |
|---|---|
| 贯穿 / 通孔 / 打通 | 刀具要穿透整个零件，两头各伸出 20~50mm |
| 盲孔 / 深 X | 刀具底部停在指定深度 |
| 同心 | 两个圆柱共用轴心 |
| 四角 | 对称放在 ±x, ±y |
| 居中 | 中心在原点 |
| 贴地 | 最低面在 z=0 |

---

## 4. 第③步之前：选路线

| 形状 | 用什么 |
|---|---|
| 长方体、板、腿、桌面 | `make_box_rsolid` |
| 圆柱、圆孔、凸台 | `make_cylinder_rsolid` |
| 圆锥、圆台 | `make_cone_rsolid`（参数叫 `bottom_radius`） |
| 球 | `make_sphere_rsolid` |
| 其它截面（L 形、六角、异形） | 线/弧 → wire → face → `extrude_rsolid` |
| 回转体（法兰、轮毂） | 线/弧 → wire → face → `revolve_rsolid` |

**拆解方法：先拆成"加"和"减"。**

1. 这个零件从哪几个基本体拼出来？（加的部分）
2. 要挖掉什么？（减的部分）
3. 每个基本体的**绝对坐标**是多少？
4. 哪些块必须真正插在一起？（不能只贴着）

---

## 5. 算子白名单（SDK 真名 + 真签名）

下面的名字和参数是 `simplecadapi` 的实际签名，**不是**旧文档里那套图节点名。不确定的时候跑：

```
sca ops <算子名> --json
```

### 5.1 体素

**`bottom_face_center` 的语义（本文件最容易错的一条，先读这段再写代码）：**

- `x`、`y` 给的是**几何中心**，盒子在 x/y 上以它为中心向两侧对称展开。
- `z` 给的是**底面**，盒子从 z 往上长 `depth`。

所以 `make_box_rsolid(width=20, height=40, bottom_face_center=(0, -350, 620))`
产生的是 **y −370 ~ −330**，不是 −350 ~ −330。

**写每个盒子之前，先把它的 `[x_min, x_max] / [y_min, y_max] / [z_min, z_max]` 自己算一遍再填参数。**

```python
make_box_rsolid(width, height, depth, bottom_face_center=(0,0,0))
# width=x 向, height=y 向, depth=z 向。
# bottom_face_center = (x 中心, y 中心, 底面 z)

make_cylinder_rsolid(radius, height, bottom_face_center=(0,0,0), axis=(0,0,1))
# 从底面圆心沿 axis 挤出 height。

make_cone_rsolid(bottom_radius, height, top_radius=0.0, bottom_face_center=(0,0,0), axis=(0,0,1))
# 注意是 bottom_radius，不是 radius。top_radius=0 就是圆锥。

make_sphere_rsolid(radius, center=(0,0,0))
```

### 5.2 布尔

```python
union_rsolid(*solids)          # 合并，至少两个
cut_rsolid(body, *tools)       # 从第一个减掉后面所有
intersect_rsolid(*solids)      # 取交集
```

`cut_rsolid` 返回的是 "solids"（复数）。如果一次切割把主体切成了两块，会返回多个；正常情况下只有一个，直接当 solid 用。切出多块时，先 `union_rsolid` 再继续。

### 5.3 轮廓 → 面 → 拉伸 / 旋转

```python
make_line_redge(start, end)                       # 直线段
make_circle_redge(center, radius, normal=(0,0,1)) # 整圆
make_angle_arc_redge(center, radius, start_angle, end_angle, normal=(0,0,1))
make_three_point_arc_redge(start, middle, end)

make_wire_from_edges_rwire(edges)                 # edges 按首尾相接顺序给
make_face_from_wire_rface(wire, normal=(0,0,1))   # 一个外轮廓
make_face_from_wires_rface(outer_wire, inner_wires, normal=(0,0,1))
# inner_wires 是列表，第一个参数是外轮廓

extrude_rsolid(profile, direction, distance)
revolve_rsolid(profile, axis=(0,0,1), angle=360, origin=(0,0,0))
```

`make_segment_redge(start, end)` 也在 SDK 里，用法和 `make_line_redge` 一样，随便挑一个用。

### 5.4 收尾

```python
make_part_rpart(part_id, body, name=None)
```

**每个 notebook 最后必须有这一步**，否则 `sca run` 找不到 product。

### 5.5 没有的算子（别试）

- `translate` / `rotate`：SDK 里没有简单的平移旋转算子。**所有几何都用绝对坐标摆好**，不要移动已有的体。真要用就用 `transform_rsolid(solid, matrix)`（4×4 矩阵），但能不碰就不碰。
- 圆角、倒角、抽壳、放样、扫掠：SDK 里有，但经过 SolidWorks 导出这条路**没有验证过**，别在这个流程里用。
- 草图类（`*_sketch_*`）：不支持，会直接抛错。

---

## 6. 写 notebook 的模板

存成 `<work>/part.py`。**注意头部那段 `# /// script` 不能少**，`sca run` 靠它识别。

```python
# /// script
# requires-python = ">=3.10"
# dependencies = ["simplecadapi"]
#
# [tool.simplecadapi]
# id = "hole-cylinder"
# revision = "1.0.0"
# ///

import marimo

app = marimo.App()

with app.setup:
    import simplecadapi as scad


@app.cell
def _():
    outer = scad.make_cylinder_rsolid(
        radius=100.0, height=1000.0,
        bottom_face_center=(0.0, 0.0, 0.0), axis=(0.0, 0.0, 1.0),
    )
    bore = scad.make_cylinder_rsolid(
        radius=25.0, height=1100.0,
        bottom_face_center=(0.0, 0.0, -50.0), axis=(0.0, 0.0, 1.0),
    )
    body = scad.cut_rsolid(outer, bore)
    return (body,)


@app.cell
def _(body):
    part = scad.make_part_rpart(
        part_id="hole-cylinder", body=body, name="带通孔圆柱",
    )
    return (part,)


if __name__ == "__main__":
    app.run()
```

**所有数字直接写 float**，不要从别处读取。这个文件是自包含的。

---

## 7. 三个完整例子

> ⚠️ **这三个例子给的是结构和写法，不是让你直接抄数值。**
> 抄之前先按 §5.1 的 `bottom_face_center` 语义，把每个盒子的
> `[x_min, x_max] / [y_min, y_max] / [z_min, z_max]` 自己算一遍。
>
> 实测教训：两个不同的 Agent 在完全相同的提示词下都照抄了 §7.2，
> 于是都继承了同一个 10mm 的围板偏移——**示例抄错，最后错得一模一样**。
> 2026-12-02 已修正本节示例，但以后新增示例同样要先验证再写进文档。

### 7.1 带通孔圆柱

需求：外径 200mm，高 1000mm，中心一个直径 50mm 的通孔。

| 名称 | 毫米 | 代码里 |
|---|---|---|
| 外径 200 | 200 | `radius=100` |
| 高 1000 | 1000 | `height=1000` |
| 孔直径 50 | 50 | `radius=25` |

```python
outer = scad.make_cylinder_rsolid(radius=100.0, height=1000.0,
                                  bottom_face_center=(0, 0, 0), axis=(0, 0, 1))
bore  = scad.make_cylinder_rsolid(radius=25.0, height=1100.0,
                                  bottom_face_center=(0, 0, -50), axis=(0, 0, 1))
body  = scad.cut_rsolid(outer, bore)
```

要点：
- 通孔刀具比零件**上下各高 50mm**（`-50` 到 `1050`）。别做成一模一样高，会变成相切。
- 盲孔则相反：刀具底面放在 `z = 高 - 孔深`，`height = 孔深`。

### 7.2 带抽屉口的桌子

需求：桌面 1200×700×30，总高 750，腿 50×50 四角，前面一块围板，中间开一个 400×60 的抽屉口。

```
总高750 ─┬─ 桌面 z 720~750
         │
         ├─ 围板 z 620~720（前侧）
         │
         └─ 腿   z 0~725
```

```python
# 桌面：z 720~750
top = scad.make_box_rsolid(width=1200.0, height=700.0, depth=30.0,
                           bottom_face_center=(0, 0, 720))

# 四条腿：z 0~725，故意比桌面底面高 5mm，插进去，避免相切
legs = [
    scad.make_box_rsolid(width=50.0, height=50.0, depth=725.0,
                         bottom_face_center=(sx * 575, sy * 325, 0))
    for sx in (-1, 1) for sy in (-1, 1)
]

# 前围板：目标 y -350~-330（与桌面前沿 -350 齐平），z 620~720
# y 中心 = (-350 + -330) / 2 = -340 ← 不是 -350
apron = scad.make_box_rsolid(width=1150.0, height=20.0, depth=100.0,
                             bottom_face_center=(0, -340, 620))

# 抽屉口：目标 y -360~-320（前后各伸出 10mm，确保切透 20mm 厚的围板）
# y 中心 = (-360 + -320) / 2 = -340
opening = scad.make_box_rsolid(width=400.0, height=40.0, depth=60.0,
                               bottom_face_center=(0, -340, 640))

frame = scad.cut_rsolid(apron, opening)
body  = scad.union_rsolid(top, *legs, frame)
```

要点：
- 腿高 725 而不是 720——多伸 5mm 进桌面，否则 `union` 报 547。
- 围板 x 宽 1150，和腿在 x=±575 处**有重叠**，不是贴边。
- 抽屉本身是独立零件，不并进桌子。这个文件的产物是**一个零件**（带抽屉口）。

### 7.3 L 型支架（任意截面）

需求：L 形截面，长边 100，竖边 80，壁厚 10，宽 50。

截面在 XY 平面，逆时针六个点：

```
(0,0) → (100,0) → (100,10) → (10,10) → (10,80) → (0,80) → 回到 (0,0)
```

```python
pts = [(0,0), (100,0), (100,10), (10,10), (10,80), (0,80)]
edges = [scad.make_line_redge(start=pts[i], end=pts[(i + 1) % len(pts)])
         for i in range(len(pts))]

wire  = scad.make_wire_from_edges_rwire(edges=edges)
face  = scad.make_face_from_wire_rface(wire=wire, normal=(0, 0, 1))
body  = scad.extrude_rsolid(profile=face, direction=(0, 0, 1), distance=50.0)
```

要点：
- 点的顺序必须首尾相接，最后一个点自动连回第一个。
- 截面的 `normal` 和拉伸的 `direction` 要**同向**（这里都是 +z）。
- 截面不能自交，不能有重复点。

---

## 8. 第④⑤⑥步：跑

在 PowerShell 里，按顺序执行。任何一步报错就停，别往下跑。

```powershell
$py  = "C:\Users\user\nl-cad\.venv\Scripts\python.exe"
$sca = "C:\Users\user\nl-cad\.venv\Scripts\sca.exe"
$work = "C:\Users\user\nl-cad\work\demo"

New-Item -ItemType Directory -Force "$work\pkg" | Out-Null
New-Item -ItemType Directory -Force "$work\out" | Out-Null

# ④ 建包
& $sca run "$work\part.py" --out "$work\pkg\part.scadpkg"

# ⑤ 导出（含 SolidWorks 脚本）
& $sca export "$work\pkg\part.scadpkg" `
    --format step --format stl --format solidworks-script `
    --output-dir "$work\out"

# ⑥ 看一下生成了什么
Get-ChildItem "$work\out" | Select-Object Name, Length

# ⑦ 驱动 SolidWorks
& $py "$work\out\part.solidworks.py"
```

说明：

- **`--format` 要重复写。** `--format step --format stl`，不是 `--format step,stl`（逗号连写会直接报参数错误）。
- **`--output-dir` 一定要给。** 不给的话 obj/step/stl 会落到当前工作目录，很难找回来。
- `sca export` 生成的是 `<名字>.solidworks.py`，**没有** `_run.py`。那个 `_run.py` 是以前的脚本，不是导出器产的。
- 导出的脚本里 `OUTPUT_PATH = None`。**跑之前把这一行改掉，填 STEP 的路径**：

  ```python
  OUTPUT_PATH = r"C:\Users\user\nl-cad\work\demo\out\part.step"
  ```

  **填 `.step`，不是 `.SLDPRT`。** 脚本内部会把扩展名换成 `.sldprt` 存一次原生零件，
  再用同一个 `OUTPUT_PATH` 存 STEP。所以这一行写 `part.step`，
  最后得到 `part.sldprt` + `part.step` 两份。

  填成 `.SLDPRT` 会怎样：原生零件照样存成功，但脚本导出 STEP 前要先 `os.remove` 这个路径，
  而它正被 SolidWorks 打开着，于是抛 `PermissionError: [WinError 32]`。
  **零件其实已经建好了**，只是命令红着退出，很容易误判成失败。

  不改这一行的话，两份都不生成。
- 不要用 `--output solidworks-script=xxx.SLDPRT` 来指定零件路径——那个参数只是给**脚本文件**改名，不会改变零件保存位置。
- SolidWorks 必须已经打开。脚本用 COM 连上去，看不见的文档会被建出来。
- **首次运行**用新建的输出目录，不要加 `--overwrite`。
- **同一个目录重跑**：`sca export` 会报 `output already exists`，而且四个格式**整批失败**（不是逐个跳过）。两个办法：
  - 先清空 `out/`：`Remove-Item "$work\out\*" -Force`，然后照常 export；
  - 或者显式加 `--overwrite`。
  注意 `sca run` 覆盖 `pkg/*.scadpkg` 不会报错，会报错的只有 `sca export`。
- 跑完的产物：`out/*.sldprt`、`out/*.step`、`out/*.stl`。

### 快速验证单个算子

不确定某个算子的参数名时：

```
& $sca ops make_cone_rsolid --json
```

---

## 9. 坑（每一条都踩过）

### 9.1 相切合并失败（错误 547）

两个实体**只是面贴面、零重叠体积**时，`union_rsolid` 会报 547。

对策：让它们真正插进去，重叠 **2~5mm**。
- 腿比桌面底面高 5mm。
- 刀具比零件上下各长 50mm。
- 围板和腿在 x 方向重叠。

**永远不要设计"刚好齐平"的接触面。**

### 9.2 单位

SDK 一律用**毫米**。SolidWorks 内部用米，但这一步由导出的脚本负责（`MM_TO_M = 0.001`）。

**你这一层不要除 1000。** 200mm 的圆柱写 `radius=100`，不是 `0.1`。

写错了不会报错，会建出尺寸差 1000 倍的零件，而且看起来"成功"了。

### 9.3 小零件会被自动放大再缩回

导出的 SolidWorks 脚本会扫所有长度取最小值。最小特征小于 5 时，整个模型先放大再建，建完缩回。

这意味着 0.2mm 的薄壁**本身没问题**。但放大倍数有上限（1e6），还会被"最大坐标"压下来（`200000 / 最大坐标`）。

**所以别把零件画在离原点几米远的地方。** 尽量让几何贴着原点。

### 9.4 直径和半径

- `make_box_rsolid` / `make_line_redge`：坐标和长度，直接用。
- `make_cylinder_rsolid` / `make_sphere_rsolid` / `make_circle_redge`：参数是 **`radius`**，直径要除以 2。
- `make_cone_rsolid`：参数是 **`bottom_radius`**，名字不一样，别写错。

### 9.5 布尔前要有体积

`cut_rsolid` 的刀具必须在主体内部**有非零体积**。刀具如果整个在主体外面，切不掉任何东西，也不报错——你会得到一个没打孔的零件。

检查方法：刀具的坐标范围必须和主体真正重叠。

### 9.6 面/线框的闭合性

- `make_wire_from_edges_rwire`：边必须首尾相接。留一个缺口就会失败。
- `make_face_from_wire_rface`：线框必须闭合、不自交、共面。
- `make_face_from_wires_rface`：第一个参数是外轮廓，`inner_wires` 是**列表**。

### 9.7 拉伸方向

`extrude_rsolid(profile=face, direction=..., distance=...)`：
- `direction` 要和面的 `normal` 同向，否则可能拉出空体或反向。
- `distance` 必须是正数。

### 9.8 输出尾部有垃圾（只和 LLM 输出有关）

如果你是在让另一个模型生成 JSON，结构化输出不保证干净收尾。用括号配平截取，不要直接 `json.loads(整段)`。

这条在你直接写 Python 时不适用。

### 9.9 文件被 SolidWorks 占着（`WinError 32`）

脚本跑完不会自动关掉文档。那个零件在 SolidWorks 里是打开的，文件锁也还在。

所以：

- **`OUTPUT_PATH` 别填 `.SLDPRT`。** 见 §8。
- **同一个输出名不要连着跑两次。** 第一次跑完，`part.sldprt` 还开着；第二次跑会先
  `os.remove` 它，失败。换个输出名，或者先在 SolidWorks 里关掉那个文档。

判断办法：报错信息里有 `另一个程序正在使用此文件`，就是这条。
去 `out\` 看，文件往往**已经存在而且大小正常**——先确认再决定要不要重跑。

### 9.10 文件生成了，但双击打不开

两种情况，都不是文件坏了。

**a) 残留锁文件 `~$xxx.SLDPRT`**

SolidWorks 打开文档时会生成一个隐藏的 `~$` 前缀锁文件（约 14 字节）。
脚本跑完、或 SolidWorks 异常退出后它可能残留，此时双击会提示"被占用"
或只能只读打开。

```powershell
Get-ChildItem <out> -Filter "~`$*" -Force          # 有没有锁文件
Remove-Item   <out>\~`$*.SLDPRT -Force             # 清掉
```

**b) SolidWorks 窗口是隐藏的**

通过 COM 连上去时，如果那个实例的 `Visible` 是 `False`，文档其实
**已经打开了**，只是窗口看不见——用户会坚定地认为"什么都没发生"。

```python
sw = win32com.client.Dispatch("SldWorks.Application")
print("visible:", sw.Visible)      # 先打印，别猜
sw.Visible = True                  # 关键一行
```

排查顺序：先看 `Visible`，再看有没有 `~$` 锁文件，最后才怀疑文件本身。

---

## 10. 自检：跑之前逐条过

```
□ 尺寸表里的每个数都换算成毫米了吗
□ 代码里的 radius 都是直径除以 2 吗
□ 所有坐标都是绝对值，没有"相对上一步"吗
□ 要合并的两块真的重叠 2~5mm 吗
□ 通孔刀具两端都伸出零件了吗
□ 刀具和主体的坐标范围真的相交吗（不是贴边、也不是完全分开）
□ 线框闭合、首尾相接吗
□ 截面的 normal 和拉伸的 direction 同向吗
□ 最后一步是 make_part_rpart 吗
□ 输出目录是新建的吗
```

十行全打勾，再去跑 `sca run`。

---

## 11. 做不了的（提前告诉用户，别硬做）

| 需求 | 为什么 |
|---|---|
| 弹簧、螺纹、螺旋线 | 执行器没有 helix 算子 |
| 自由曲面、放样、扫掠 | 未验证，不从这条路走 |
| 圆角、倒角、抽壳 | 需要选边，选边不稳 |
| 装配体、约束、运动 | 这条链路只出单个零件 |
| 材质、外观、质量 | 和几何无关 |

遇到这些，直接说"这条流水线做不了"，不要假装能做。

---

## 12. 失败怎么定位

| 现象 | 原因 | 改哪 |
|---|---|---|
| `sca run` 说找不到 product | 最后没有 `make_part_rpart` | 加上去 |
| `sca run` 报 notebook 格式错 | 缺头部 `# /// script` 块 | 补上 |
| 报 547 | 相切 | 让两块重叠 2~5mm |
| 零件尺寸差 1000 倍 | 你多除了一次 1000 | 只写毫米 |
| 孔没打出来 | 刀具在主体外面 | 核对坐标范围 |
| 形状对但比例全错 | 直径当成了半径（或反过来） | 除 2 |
| 面/线框相关报错 | 不闭合、不自交、不共面 | 重新排点 |
| `sca export` 报校验失败 | 包不完整 | 先跑 `--check` 看详情 |
| SolidWorks 脚本跑完没文件 | 没启动 SolidWorks / 模板路径不对 | 先手动开 SolidWorks |
| 脚本报 `PermissionError [WinError 32]` | `OUTPUT_PATH` 填成了 `.SLDPRT`，导 STEP 前要删它，而它被 SolidWorks 占着 | 改填 `.step`；零件其实已经存下来了 |
| 第二次跑报 `WinError 32` | 上一轮的文件还在 SolidWorks 里开着 | 先关掉那个文档，或换个输出名 |
| 打开零件"看不见" | 视图缩放没自适应 | 导出的脚本已处理，重跑一次 |

---

## 13. 一段完整的对话示例

**用户**：做一个圆柱，外径 20cm，高 1m，中间打个 5cm 的贯穿孔。

**你**（不需要再问，数齐了）：

| 名称 | 原值 | 原单位 | 毫米 |
|---|---|---|---|
| 外径 | 20 | cm | 200 |
| 高 | 1 | m | 1000 |
| 孔直径 | 5 | cm | 50 |
| 关系 | 贯穿 | — | 刀具 z −50 ~ 1050 |

然后写 `part.py`（就是 §6 那个模板），跑：

```powershell
& $sca run "$work\part.py" --out "$work\pkg\part.scadpkg"
& $sca export "$work\pkg\part.scadpkg" --format step --format stl --format solidworks-script --output-dir "$work\out"
# 把 out\part.solidworks.py 里的 OUTPUT_PATH 改成 "$work\out\part.step"
& $py "$work\out\part.solidworks.py"
```

**你**：零件已生成，在 `<work>\out\`。外径 200mm，高 1000mm，中间 50mm 通孔。

---

## 14. 给 Agent 的纪律

1. **先自检。** 环境不全就开工，报出来的错会伪装成几何错误，白花时间。
2. **先问再写。** 缺尺寸就问，不要猜。
3. **先表后码。** 尺寸表写出来，再写代码。
4. **一次一层。** 先跑 `sca run` 验证几何，再跑 `sca export`。
5. **报错就读报错。** 不要重试同一个写法。
6. **做完说清楚产物在哪。** 给出路径和尺寸确认。

---

## 15. 建完怎么验收（不能只看"命令没报错"）

命令返回 0、SolidWorks 能打开，**都不等于几何正确**。
下面三项交叉核对，全过才算完成。

### 15.1 从 STL 直接算，不依赖 SolidWorks

```python
import struct

p = r"<out>\part.stl"
with open(p, "rb") as f:
    f.read(80)
    n = struct.unpack("<I", f.read(4))[0]
    xs, ys, zs = [], [], []
    for _ in range(n):
        v = struct.unpack("<12fH", f.read(50))
        for k in range(3):
            xs.append(v[3 + k * 3]); ys.append(v[4 + k * 3]); zs.append(v[5 + k * 3])

print("bbox   x[%.1f, %.1f] y[%.1f, %.1f] z[%.1f, %.1f]"
      % (min(xs), max(xs), min(ys), max(ys), min(zs), max(zs)))
print("z levels", sorted({round(z, 1) for z in zs}))
```

### 15.2 三项硬指标

| 指标 | 怎么判 | 不对说明什么 |
|---|---|---|
| **包围盒** | 必须等于设计的整体外形尺寸 | 某方向多一截/少一截，第一个暴露 |
| **体积** | 和手算值对照，差 >1% 就是有误 | 重叠没算、刀具没切透、尺寸写错 |
| **z 分层** | 每个特征的高度都应出现在顶点里 | 少一层 = 那个特征没建出来 |

体积手算对照（桌面例子）：

| 部件 | 算法 | 数值 (mm³) |
|---|---|---|
| 桌面 | 1200×700×30 | 25,200,000 |
| 腿 ×4 | 50×50×725 ×4 | 7,250,000 |
| 围板 | 1150×20×100 | 2,300,000 |
| 减：抽屉口 | 400×20×60 | −480,000 |
| 减：腿顶重叠 | 50×50×5 ×4 | −50,000 |
| 减：围板腿重叠 | 25×20×100 ×2 | −100,000 |
| **合计** | | **34,120,000** |

### 15.3 包围盒是抓偏移的第一道网

本次实测：围板中心误写成 `-350`（应为 `-340`）时，
包围盒 y 最小值立刻变成 **−360**，比桌面最外侧的 −350 多出 10mm。
**任何"某个方向多出来一截"，都会先在包围盒上现形。**

### 15.4 别用"看起来对"代替验收

SolidWorks 视图是 Y 轴朝上，本 SDK 是 Z 轴朝上，打开时零件可能"躺着"。
看着别扭不代表尺寸错，看着顺眼也不代表尺寸对——**只认数字**。

---

*这套流程取代了旧的 `CAD_PACK/` 两层方案。旧方案要求嘴和脑是两个不同的模型；现在一个模型全做完，中间产物只是为了让你自己能核对，不是模型之间的交接。*
