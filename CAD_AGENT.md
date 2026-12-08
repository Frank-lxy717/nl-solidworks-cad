# CAD_AGENT.md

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
```

每一步都有验收条件，不满足就别往下走。

---

## 1. 环境：先自检，全 PASS 再动

**这一步不能跳。** 下面写的路径是本机的，换一台电脑一定不一样。每次开始干活前跑一遍 1.2 的脚本，哪一项 FAIL 就按 1.4 修。

> **先确认一件事**：这个 SDK 自带一份官方 skill，装好就是给 Agent 读的
> 完整说明书（路由 + 分批读 + 角色化流程 + 验证门禁），比本文件更全。
>
> ```powershell
> & $sca skill targets    # 输出里有 dsh
> & $sca skill where      # 本机实测：C:\Users\user\.agents\skills\simplecadapi
> & $sca skill install    # 装到上面那个路径
> ```
>
> **本文件与它的分工**：本文件只负责"这台机器怎么连上 SolidWorks"
> （§1 环境、§8 跑法、§9 本机踩过的坑）；建模流程、选边、验证、装配体
> 一律以官方 skill 为准，不要在这里重复一份会过期的版本。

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

- 表面粗糙度、公差标注、热处理 → 这条流水线做不了（见 §11 的 C 类）
- 材料、颜色、质量 → 能设能测（METADATA_ONLY，见 §11 的 B 类），但和几何无关，不主动问
- 圆角、倒角 → 可以问，但建之前必须先读 §9.10 的选边纪律
- 用户已经用常识说清楚的（"四条腿的桌子"就是四条腿）

### 规则

1. 一次最多问 5 条，编号列出。**有人能回答就停下来等**；没人能回答（批处理、
   无人值守）就进第 4 条，不许卡住也不许瞎猜。
2. 不要自己编一个数然后继续。编出来的尺寸不会被发现，会建出一个错的零件。
3. 用户说"你看着办"的时候，才允许用常识默认值，并且**把默认值写出来**让他确认。
4. **假设台账**：任何没问到就用了的值，必须记成一行

   | 值 | 依据 | 怎么改 | 哪条检查能证明它错 |
   |---|---|---|---|
   | 桌面厚 30mm | 用户说"常规厚度" | 改尺寸表第 1 行 | 体积与目标重量的换算 |

   四个字段缺一不可。**"问过"和"记过"必须占一个**——两个都没有才是失败，
   不是"停下来等"才算稳妥。
5. 开工前在回复第一行写 `Mode: 交互` 或 `Mode: 无人值守`。模式只改变"谁来决定"，
   **不改变"要验什么"**。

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

```python
make_box_rsolid(width, height, depth, bottom_face_center=(0,0,0))
# width=x 向, height=y 向, depth=z 向。bottom_face_center 是底面中心。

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

### 5.5 算子边界：分三类，别混着说

判定依据是 `simplecadapi\translator\solidworks_translator\capabilities.py` 的
`_GEOMETRY_OPS` / `_PRODUCT_OPS` 白名单。级别 `EMULATED` = 由生成的 COM 脚本重建。

代码里调用不带 `make_` 前缀（`fillet_rsolid`），白名单里带（`make_fillet_rsolid`）；
查某个算子在不在白名单、参数怎么填，用 `sca ops <名字> --json`。

**① 白名单内、可直接用（EMULATED）**

```python
fillet_rsolid(solid, edges=..., radius=...)      # 圆角
chamfer_rsolid(solid, edges=..., distance=...)   # 倒角
shell_rsolid(solid, faces=..., thickness=...)    # 抽壳
sweep_rsolid(...) / loft_rsolid(...)             # 扫掠 / 放样
make_helix_redge(...)                            # 螺旋线
translate_shape(...) / rotate_shape(...) / mirror_shape(...)   # 平移 / 旋转 / 镜像
```

用它们之前必须先读 §9.10 的选边纪律：这几个算子的失败方式是**静默选错边**，
不是报错。第一次用先做最小探针。

**已实测的算子（本机 SW2025，2026-12-08，探针在 `work\probe_ops\`）**

| 算子 | 结果 | 证据 / 限制 |
|---|---|---|
| `fillet_rsolid` 全棱 R2 | ✅ | STEP 体积 7804.696 与手算一致；面 26（6 平面+12 圆柱+8 球）；SLDPRT 里是原生 `Fillet` |
| `chamfer_rsolid` 全棱 C2 | ✅ | STEP 7562.667 与 OCCT 一致（日志里有一次 `equal_distance` 降级尝试，最终成功） |
| `sweep_rsolid` 平面路径 | ✅ | STEP 1570.796；**路径必须共面** |
| `sweep_rsolid` 垂直/空间路径 | ❌ | `Profile point lies outside its SolidWorks sketch plane`（偏离 20mm） |
| `loft_rsolid` 方→方 | ✅ | STEP 4666.667；走 SolidWorks `Blend2TangentCompatibility` 回退签名 |
| `shell_rsolid` | ❌ | `Geo selector did not match a stable candidate`——20³ 和 40×30×20 两种零件都失败，选面匹配不上 |
| `make_helix_redge` + sweep | ❌ | 能建出 `Helix` + `Sweep` 特征，但 STEP 体积 168.977 vs OCCT 207.151（−18.4%）；`is_frenet=True` 更是 −24.174（负体积）→ **静默几何错误** |
| `translate_shape` | ✅ | STEP 8000，bbox 由 [−10,10] 平移到 [90,110] |
| `rotate_shape` 45° | ✅ | STEP 8000，bbox ±14.14 |
| `mirror_shape` | ✅ | STEP 8000，bbox [190,210] |

**结论**：7 个可用，2 个不可用（`shell_rsolid`、helix 扫掠），`sweep_rsolid` 另有"路径必须共面"的限制。
不可用的两个里，shell 和 sweep-垂直路径都是**报错明确**的；只有 helix 是**静默错误**——
零件建出来了、特征树里有 `Helix` 和 `Sweep`、体积却不对。这种最危险，必须靠体积核对才能发现。

**② 白名单外、真不能用**

- `transform_rsolid`（4×4 矩阵变换）——canonical 名 `make_transform_rsolid` 不在白名单，
  导出直接报 `unsupported SolidWorks operations`。要变换就在建模时用绝对坐标摆好，
  或者用 ① 里的 `translate_shape` / `rotate_shape`。

**③ 草图：确实不可用（实测 46 个草图算子，44 个被拒）**

```text
过白名单的只有两个：make_face_from_sketch_rface / make_wire_from_sketch_rwire
但造 Sketch 的 make_sketch_rsketch 本身被拒，所以这条链是断的。
```

所以二维轮廓一律用 `make_line_redge` / `make_three_point_arc_redge` 拼显式边，
再用 `make_wire_from_edges_rwire` → `make_face_from_wire_rface`。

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

# 前围板：x -575~575，y -350~-330，z 620~720
apron = scad.make_box_rsolid(width=1150.0, height=20.0, depth=100.0,
                             bottom_face_center=(0, -350, 620))

# 抽屉口：x -200~200，y -360~-320（穿透围板），z 640~700
opening = scad.make_box_rsolid(width=400.0, height=40.0, depth=60.0,
                               bottom_face_center=(0, -360, 640))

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
- 输出目录用新建的。不要覆盖已有文件，`--overwrite` 不要加。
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

### 9.10 选边（fillet / chamfer / shell 之前必读）

`01_研究报告.md` §6.3 那个"18 条 vs 16 条"的坑，根因不是内核差异，是**选边方法**。
按下面的顺序选，别用几何窗口硬猜：

1. **首选：真实共享边界**
   ```python
   edges = ql.shared_boundary(body_a, body_b, to_kind="edge").resolve(body)
   ```
   两个体的交接边就用这个——是真实边界，不是"在某个坐标窗口里看起来像"。

2. **次选：role tag 谓词**
   建特征时打 `apply_tag(shape=..., tag="role.xxx")`，选的时候按 tag 取。
   tag 会跟着后续布尔/圆角一路传下去，比坐标稳定。

3. **最后：几何窗口**
   只在 1、2 都不可用时用，且**必须**：

   - 调 `fillet_rsolid` 之前先打印 **selection card**：条数 + 每条边的 length 和 center；
   - 用 `.exactly(n)` 断言基数，`n` 来自设计意图，**不许"试到成功"**；
   - 带 tag 的渲染一次 `render_screenshot_rpath(..., highlight_tags=[...])`，并写明视图。

**三条反模式（踩过，别再踩）**

- 用 Python 循环裸枚举 `get_edges()` 再后置过滤 —— 布尔和圆角会重编号拓扑，索引不可靠；
- 用 `for r in radii: try: ... except: pass` 试半径 —— 成功一次只说明选择不可控；
- 数生成的 `face.*` tag 数量当证据 —— 那证明"操作跑了"，不证明"落在对的边上"。

**为什么必须做**：`fillet_rsolid` 在 26 条无关边上倒圆角，返回的也是一个合法实体。
"调用成功"不反驳任何选错边的可能。

---

## 10. 门禁：每条都要有产物，不是"我觉得过了"

自检清单能勾，是因为它是判断题；门禁要求的是**产物**。下面每条后面括号里
写的是"什么产物能证明它"，没有产物就是没过。

| 门禁 | 通过判据（产物） |
|---|---|
| 尺寸表已写进回复 | 回复里有那张表，表里每个数都有"原值/原单位/毫米"三列 |
| 直径已除以 2 | 代码里的 `radius=` 行，逐个对回尺寸表 |
| 没有相对坐标 | `grep` 代码，不存在"上一步结果再平移"的写法 |
| 要合并的两块真重叠 | 两块坐标区间求交，交集体积 > 0，把区间打印出来 |
| 通孔刀具两端伸出 | 刀具与主体的坐标区间，两端各差 20~50mm，打印出来 |
| 线框闭合 | `make_wire_from_edges_rwire` 前后各打印一次边数与端点 |
| 截面 normal 与拉伸 direction 同向 | 打印两个向量，点积 > 0 |
| 最后一步是 `make_part_rpart` | 代码末段可见 |
| 输出目录是新建的 | `Test-Path` 返回 False |
| 每个布尔结果都过了门禁 | 每个 `union/cut` 之后都打印了一次体积，不只最后一次 |

**没跑的检查，交付时必须写"没跑"。** 暗示跑过是头号汇报失败。

---

## 11. 能力分级：能做 / 能表达但不承诺 / 真不能

**A. 能做（✅ 已实测 / ⚠️ 声明支持但未实测）**
- ✅ 圆角、倒角、扫掠（**仅平面路径**）、放样、平移、旋转、镜像
- ⚠️ 材质、外观、质量（METADATA_ONLY，未实测）
- ❌ **抽壳实测失败**（选面匹配不上）、**螺旋线实测失败**（空间路径扫掠几何错）——详见 §5.5 的实测表

**B. 能表达语义，但不承诺 SolidWorks 原生等价物（METADATA_ONLY）**
- 装配体、固定/转动/滑动约束、约束求解
  → 可以出装配语义、导 STEP、查干涉；**拿不到可拖动的原生装配特征树**。
  需要时走官方 `workflows/assembly-product-build.md`，别按单零件流程硬套。

**C. 真不能（会给用户错误期望，直接说）**
- `transform_rsolid` 矩阵变换（导出白名单外）
- 草图算子（44/46 被拒）——二维轮廓用显式边拼
- 抽壳、螺旋线（实测失败，见 §5.5）
- 自由曲面重建（无该级算子）

遇到 C，直接说"这条流水线做不了"；遇到 B，说清"能到什么程度"；遇到 A，
别因为"没试过"就拒绝——先做最小探针。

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
| 脚本 exit code 1，但产物都在 | `DeprecationWarning: MakeIID is deprecated` 走 stderr，PowerShell 把它当成 `NativeCommandError` | **先看 `out\` 里有没有 `.SLDPRT` 和 `.step`，别只看退出码**；文件都在就是成了 |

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

## 15. 交付报告：必须写"没做什么"

每次交付，按这个模板写，缺项就是没交付：

```text
产物
  <work>\out\part.SLDPRT   <大小>KB   特征树 N 项
  <work>\out\part.STEP     <大小>KB
    （路径 + 大小，不写"已生成"）

几何复核
  体积      <实测> mm³   （手算 <值>，偏差 <%>）
  表面积    <实测> mm²
  包围盒    <x×y×z>      （注意：包围盒会偏大，只作参考）
  实体数    1

做过的检查
  - <检查名>：通过 / 不通过（结论一句话）

**没跑的检查**
  - <检查名>：没跑，因为 <原因>

做过的假设
  - <假设> | 依据 <...> | 怎么改 <...> | 哪条检查能证明它错 <...>

不知道的
  - <比如"没验过这个零件在 x 方向受力"——不要用几何数据暗示强度>
```

最后一条尤其重要：**不许用"几何看起来对"去暗示强度、疲劳、公差或可制造性合格。**

---

*这套流程取代了旧的 `CAD_PACK/` 两层方案。旧方案要求嘴和脑是两个不同的模型；现在一个模型全做完，中间产物只是为了让你自己能核对，不是模型之间的交接。*
