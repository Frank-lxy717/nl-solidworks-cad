# 07 · GitHub 对标与方案优化

> **落地状态（2026-12-04）**：M1–M10 已全部落到 `CAD_AGENT.md`、`01_研究报告.md`、`00_先读我.md`
> 和仓库 `.gitignore`，基线提交 `3e595d5`。另外补了三处一致性收尾（`CAD_AGENT.md` §2 的"不用问的"、
> `00_先读我.md` 的"❌ 不能"与"下一步"）。本文档保留为修改依据与备选方案记录。

> 对象：`E:\CAD建模\` 现有方案（`00_先读我.md` / `01_研究报告.md` / `CAD_AGENT.md` / `02_实验日志.md` / `05_源代码\`）
> 方法：先拆关键词检索 GitHub，只留与「自然语言 → 可编辑参数化 CAD」直接相关的资料；再逐环节对齐比较；最后给出可直接替换的改法。
> 所有"硬事实"（SDK 能力、被拒算子清单、`sca` 子命令）都是在本机 `C:\Users\user\nl-cad\.venv`（simplecadapi **2.3.0.post1**）上实测的，不是查文档抄的。测法写在每节末尾，可复现。

---

## 0. 结论摘要

现有方案的技术判断有一处系统性偏差：**它把"我们没验证过"写成了"这东西做不了"**，于是 `CAD_AGENT.md` 主动关掉了一批 SDK 已经声明并实现的能力（圆角、倒角、抽壳、扫掠、放样、螺旋线、平移/旋转/镜像、材质/质量），代理读到 §11 会直接拒绝用户这类需求。

同时，方案意图"用一份手册让任意 Agent 干完整个活"，而这个 SDK 自带的正是一套按这个意图设计的 skill（路由 + 分批读 + 角色化流程 + 门禁），且本机已能直接安装到 DSH。现有 `CAD_AGENT.md` 是另起炉灶重写了一遍，结果是**篇幅更长、边界更窄、验证更弱**。

建议不是推倒重来，而是三件事：**修边界**（§5.5 / §11）、**换验证**（自检清单 → 门禁绑定产物）、**补流程**（假设台账 + 选边纪律）。

---

## 1. 检索与筛选

### 1.1 关键词与选取依据

课题拆成四个可检索引面，每个面各配中英文词：

| 检索面 | 用的词 | 为什么选它 |
|---|---|---|
| **方案直接依赖的 SDK** | `simplecadapi` | 方案的整条链路（`sca run` / `sca export` / 算子白名单）都长在这个库上。它的官方做法是**必查项**，不是"参考资料" |
| **同目标竞品** | `text to CAD LLM`、`cadquery llm`、`LLM agent parametric CAD feature tree generation` | 直接搜"自然语言 → 可编辑 CAD"的实现，用来对齐流程与门禁 |
| **执行层架构** | `solidworks mcp server llm`、`solidworks api mcp` | 方案的痛点是"SolidWorks API 脆弱、选边不稳、静默失败"，这一面看别人怎么包 COM |
| **知识载体形式** | `cadquery-llm-skill`、skill 类项目 | 方案本质是"给 Agent 读的说明书"，看同类用什么形式组织文档 |

补充检索面（本轮未深挖，因为与"单零件建模"主链路距离较远）：`Text2CAD` / `CAD-Recode` / `cadrille` / `StepCAD`（点云或网格逆向）、`CADIR`（跨后端中间表示，即本 SDK 的论文出处）。

**关键词为什么是这几个、不是别的**：方案的目标物是"SolidWorks 原生可编辑特征树"，不是网格、不是图片、不是点云。所以凡是"从网格/图片/点云生成模型"的词（`text to 3D`、`image to 3D`、`mesh generation`）都不进主检索面——检索到了也不看，因为交付物形态不同（见 1.2 剔除项）。

### 1.2 筛选标准与结果

**保留（精读 README 或在本机核过代码）**

| 资料 | 相关点 | 读到的深度 |
|---|---|---|
| [`PhySpace/SimpleCADAPI`](https://github.com/PhySpace/SimpleCADAPI) ⭐203 | 方案直接依赖的 SDK；自带 `skill/` 官方 Agent 说明书；CADIR 论文 artifact | 读了 README、`docs/skill-design.md`、本地安装包内 `skill/resources/` 全部结构、`SKILL.md`、`workflows/single-part-modeling.md`、`discipline/core-rules.md`、`discipline/geometric-validation.md`、`translator/solidworks_translator/capabilities.py` |
| [`vanyu0710/Varen-AI-CAD`](https://github.com/vanyu0710/Varen-AI-CAD) ⭐67 | 中文、同目标（"一句话 → 参数化 BRep 装配"）、明确的门禁与失败阻断 | README 全文 |
| [`just1step/solidworks-mcp`](https://github.com/just1step/solidworks-mcp) ⭐37 | SolidWorks COM 会话管理（tray Hub 持有共享 STA 会话）、版本支持矩阵 | README 全文 |
| `kilwizac/solidworks-api-mcp` ⭐9 | 把 14000+ SolidWorks API 方法做成可检索索引，正对"API 只有命令级接口"这一痛点 | 仅搜索结果摘要 |
| `lildebil0/solidworks-mcp` | build123d B-rep + PNG 视觉反馈 + 可选 SolidWorks COM 桥 | 仅搜索结果摘要 |
| [`Kai-Jungsthoefel/SOMA`](https://github.com/Kai-Jungsthoefel/SOMA) ⭐592 | CadQuery 参数化建模 + 自选 coding agent 的桌面形态 | 仅搜索结果摘要 |
| `jmwright/cadquery-llm-skill` ⭐14 | 用 skill 文件教 LLM 理解 BRep 建模，与 `CAD_AGENT.md` 同一形式 | 仅搜索结果摘要 |

**剔除（及理由）**

| 剔除对象 | 理由 |
|---|---|
| `Text2CAD` / `cadrille` / `StepCAD` / `CAD-Recode` | 输入是点云/网格/序列，输出是 CAD 序列或代码；本方案输入是中文、输出是 SolidWorks 原生特征树，**任务定义不同**，只在"评估方法"上可参考，不进主比较 |
| 纯渲染/查看器类仓库 | 不产生可编辑特征树，与"可编辑性"这条学术分水岭无关 |
| 商业闭源产品（MecAgent / Zoo / Backflip） | 无源码可比较，只能作"别人做到哪"的参照 |
| 星标高但方向是网格生成的项目 | 同第一行 |

### 1.3 硬事实核验（本机实测，这是后面所有判断的依据）

```text
simplecadapi 2.3.0.post1 · solidworks_translator/capabilities.py
```

`_GEOMETRY_OPS`（33 项，`SupportLevel.EMULATED`——由生成的 COM 脚本重建）中含：

```
make_fillet_rsolid   make_chamfer_rsolid   make_shell_rsolid
make_sweep_rsolid    make_loft_rsolid      make_helix_redge
make_translate_rshape  make_rotate_rshape  make_mirror_rshape
make_select_redge      make_select_rface   apply_tag_rselection
```

`_PRODUCT_OPS`（24 项，`SupportLevel.METADATA_ONLY`——保留语义数据，不承诺等价原生特征）中含：

```
make_assembly_rassembly          make_add_component_rassembly
make_place_component_rassembly   make_fixed_constraint_rassembly
make_revolute_constraint_rassembly  make_prismatic_constraint_rassembly
make_solve_assembly_constraints_rassembly
make_material_rmaterial          make_assign_material_rpart
```

**被 SolidWorks 导出拒绝的草图算子：44 个（共 46 个草图算子，仅 2 个过白名单）**

```
过白名单：make_face_from_sketch_rface, make_wire_from_sketch_rwire
被拒：make_sketch_rsketch 及 add_* / constrain_* / trim_* / fillet_corner_* 等 44 个
```

被拒的两个"幸存者"输入是 `Sketch` 对象，而造 `Sketch` 的 `make_sketch_rsketch` 本身被拒——所以**草图在 SolidWorks 导出链路上确实不可用**。这一条原方案判断正确（见 2.5）。

**`sca` 子命令实测**

```
sca skill targets  → omp opencode zcode claudecode codex dsh kimicode
sca skill where    → C:\Users\user\.agents\skills\simplecadapi
```

即：官方 skill **支持 DSH**，且本机已能安装。

**复现命令**

```powershell
$py = 'C:\Users\user\nl-cad\.venv\Scripts\python.exe'
$code = @'
import simplecadapi as scad
from simplecadapi.translator.solidworks_translator.capabilities import _GEOMETRY_OPS, _PRODUCT_OPS
from simplecadapi.recording.serializer import CANONICAL_OP_SET
print("geom ops:", len(_GEOMETRY_OPS), "product ops:", len(_PRODUCT_OPS))
sk = sorted(o for o in CANONICAL_OP_SET if "sketch" in o)
print("sketch total:", len(sk), "pass:", [o for o in sk if o in _GEOMETRY_OPS])
for n in ["translate_shape","rotate_shape","mirror_shape","transform_rsolid","fillet_rsolid","chamfer_rsolid","shell_rsolid"]:
    print(n, hasattr(scad, n))
'@
$code | & $py -
& 'C:\Users\user\nl-cad\.venv\Scripts\sca.exe' skill targets
```

---

## 2. 逐项比较

比较口径：左边是**本方案对应环节**，中间是**相关资料的做法**，右边是**差异**。差异下面标注依据编号（B1…B12），第 4 节统一给原因。

### 2.1 知识载体：单文件 vs 路由 + 分批

| | 本方案 | 官方 skill |
|---|---|---|
| 形态 | `CAD_AGENT.md` 单文件 **711 行**，要求"整段读完再开工" | `SKILL.md` **101 行**做路由，按 7 条 route 分发，每条 route 首批阅读 ≤1200 行；API 页 400+ 张，**每步只读当前要用的** |
| 阅读成本 | 不论任务多简单，都要吃掉 711 行 | 建单零件只读 5 个文件；做装配只读另外 4 个 |
| 维护 | 一条规则只存在一处，改一处 | 一条规则一个文件，有 `lint.py` 检查"页面是否守约" |
| 编译目标 | 只有"任意 Agent 读 Markdown" | 同一份源编译到 7 个 harness（含 **dsh**） |

**差异**：本方案的"一份文件全读"在**小任务上是浪费、在大任务是丢失**——`CAD_AGENT.md` §11 列了 5 类"做不了"，而真正需要的信息（选边纪律、验证门禁）根本没写进去，因为 711 行已经装不下。（B1）

### 2.2 流程结构：线性管道 vs 角色化 TDD

| | 本方案 | 官方 single-part-modeling |
|---|---|---|
| 流程 | 自检 → 澄清 → 尺寸表 → 写 notebook → `sca run` → `sca export` → 跑脚本（6 步线性） | 5 个角色：Requirement Confirmer → Master Planner → **Verifier Planner** → Builder → Exporter |
| 验证时机 | **建完再验**（§10 是"跑之前逐条过"的人工勾选） | **Verifier before model**：先定义并跑通本阶段的验证契约，才允许改模型源；"A model is not accepted because it builds; it is accepted only when the prepared checks pass" |
| 阶段串行 | 无阶段概念 | "Serial stages, no bundling"——不许提前准备下一阶段的产物 |
| 失败 | 报错就读报错、不要重试同一写法（§14.5） | 失败**不推进 TODO**，追加一条 `repair:` 指回**拥有失败的那个产物**（模型或验证契约），重复同一循环 |

**差异**：本方案的验证发生在最后，而方案自己在 `01_研究报告` §6.2 / §6.3 记的两个大坑（547 静默失败、圆角选边）**恰恰只有在最后才被发现**。（B2）

### 2.3 需求澄清：问 5 条 vs 假设台账 + 双模式

| | 本方案 | 官方 |
|---|---|---|
| 提问 | 一次最多 5 条，编号列出，停下来等回答；"你看着办"才允许默认值 | `REQUIREMENTS.md` 模板 + **假设台账**：`value / evidence / how to change it / the check that would show it wrong`（值、依据、怎么改、哪条检查能证明它错） |
| 无人值守 | 没有这个概念（只有"停下来等"） | **两种模式**：interactive / unattended，写进 brief 第一行；"The mode changes who decides, never what is checked" |
| 阻塞项 | 问，或按"看着办"给默认值 | Ask-or-Record：要么问一次（批量的），要么记进台账。**两者都不做才是失败** |

**差异**：本方案把"无人值守"当成事故（停下来等），官方把它当一等模式——每个门禁都有对应的产物化替代。`01_研究报告` §8 把"听懂人话"列为最大空白，实际上**"无人值守时怎么在不问人的前提下不瞎编"**才是更具体的缺口。（B3）

### 2.4 几何选择（选边）：魔数窗口 vs QL 谓词 + 证据卡

这是两份材料差距最大的一处，也正好压在 `01_研究报告` §6.3 那个"最有价值"的问题上。

| | 本方案 §6.3 的做法 | 官方 `geometric-validation.md` |
|---|---|---|
| 选边手段 | 限定 `geom.type == "CIRCLE"`；再排除 `center.z` 落在 `±(r − 0.01)` 上的边 | 三级优先：① `ql.shared_boundary(body_a, body_b, to_kind="edge")`（真实共享边界）→ ② `role.*` tag 谓词 → ③ **几何窗口（最后手段）** |
| 数量校验 | 无（"结果选中了 18 条 / 16 条"是**事后**发现） | 调 `fillet`/`chamfer` **之前**：打印 selection card（每条边的 length 与 center）→ `.exactly(n)` 断言基数，且 n 来自设计意图、**不许"试到成功"** |
| 可视化 | 无 | 带 tag 的选择渲染一次：`render_screenshot_rpath(..., highlight_tags=[...])`，并写明用的视图 |
| 反模式 | — | 明确列为 anti-pattern 的恰好是本方案的做法：裸枚举拓扑 + 后置过滤列表、用 `except: pass` 枚举候选边×半径 |

**差异**：本方案的 `±(r − 0.01)` 是一个**魔数窗口**，属于官方三级里的"最后手段"，且缺少基数断言与渲染确认。它在当前零件上能跑通，但换一个 `r` 或换一个扫掠体就可能失效，而失效形式是**静默的**（倒角落在 26 条无关边上也算成功）。（B4）

**旁证**：Varen-AI-CAD 的内核 v2.28 更新项里写着"**精确选边谓词**、圆角/倒角**试算与最大半径**、实体镜像、受控 STEP 导入、拓扑测量"——同类工程独立走到了同一个解法（谓词 + 试算），而不是几何窗口魔数。

### 2.5 能力边界声明：本方案主动关掉了 8 类已声明能力

| 需求 | `CAD_AGENT.md` §11 现写 | 实测事实 |
|---|---|---|
| 弹簧、螺纹、螺旋线 | "执行器没有 helix 算子" | 白名单有 `make_helix_redge` |
| 自由曲面、放样、扫掠 | "未验证，不从这条路走" | 白名单有 `make_loft_rsolid` / `make_sweep_rsolid`，emitters 已注册 |
| 圆角、倒角、抽壳 | "需要选边，选边不稳" | 白名单有 `make_fillet_rsolid` / `make_chamfer_rsolid` / `make_shell_rsolid` |
| 装配体、约束、运动 | "这条链路只出单个零件" | `_PRODUCT_OPS` 有装配 + 固定/转动/滑动约束 + 求解，级别是 **METADATA_ONLY** |
| 材质、外观、质量 | "和几何无关" | 有 `make_material_rmaterial`、`make_assign_material_rpart`（METADATA_ONLY），API 有 `measure_part_mass_rmassreport` |

另外 §5.5 那句"`translate` / `rotate`：SDK 里没有简单的平移旋转算子"也是错的：`scad.translate_shape` / `rotate_shape` / `mirror_shape` 都真实存在（实测 `hasattr` 全 True），对应的 canonical op `make_translate_rshape` / `make_rotate_rshape` / `make_mirror_rshape` 都在白名单里。

**唯一确实不支持的矩阵变换**是 `transform_rsolid`（canonical `make_transform_rsolid` 不在白名单）——这一条原方案是对的。

**必须说清楚的分寸**：`EMULATED` 是 SDK 的**声明**，不等于在我们这台机器上实测跑通过。`01_研究报告` §6.3 记录的选边困难是真实的。所以正确的写法不是"能做"，而是"**声明支持、本方案未验证**"，并把验证成本说清楚——而不是替用户永久判死刑。（B5）

### 2.6 验证与门禁：人工勾选 vs 产物绑定

| | 本方案 | 官方 |
|---|---|---|
| 形式 | §10 十个 `□` 的人工自检；`01_研究报告` §7 的"体积 + 表面积"交叉验证（方法本身很扎实，实测 0.0013%） | **P1 gates bind artifacts**：门禁只认产物——打印出来的 QL 事实、定向测量、具名渲染视图、填完的 brief 字段。"A feeling of success is not a result" |
| 每步事实 | 无 | **Incremental grounding**：每个主要步骤打印一条小 QL 事实（选中面数、中心、边数、体积、包围盒）。只打印能验证当步的事实，**不许打印整个实体** |
| 布尔结果 | 靠最后体积核对 | **每一个布尔结果都要过门禁**，不只最后一个——"correct bounds and volume, one bad face"能一路活到下一步才爆 |
| 可重放 | 无 | **Replay as a gate**：`export_model_json` → 在新进程 `replay_model_json`，比对数量/数值。没跑过的重放是声称，不是检查 |
| 报告口吻 | — | **Report only what ran**：没跑的检查必须写"没跑"，暗示跑过是头号汇报失败 |

**差异**：本方案的验证强度不弱（体积/表面积交叉验证精度 0.0013%，实测数据很硬），但**验证的对象太靠后、颗粒度太粗**。它验的是"最终零件对不对"，官方验的是"每一步有没有漂"。（B6）

### 2.7 执行层：每次自启 COM vs 共享会话 Hub

| | 本方案 | `just1step/solidworks-mcp` |
|---|---|---|
| COM 会话 | 每次跑脚本自己 `Dispatch`；`ExitApp()` 异步导致"拿到正在死掉的进程"，用 20 次 × 0.5 秒重试兜 | tray Hub **持有唯一的共享 COM/STA 会话**，客户端经 proxy 接入：`client → proxy → hub → MCP tools → SolidWorks` |
| 版本矩阵 | `SldWorks.Application.33`（2025）/ 31（2023），SDK `versions.py` 只认这两项 | 2024 certified / 2025 targeted / 2026 blocked / 更老和更新 unsupported，**按版本开关高风险变更工作流** |
| 失败定位 | 报错信息 + `out\` 目录看文件 | `logs/` 目录 |

**差异**：本方案的"关掉再重开"是**为了绕开自己造成的会话问题**（§6.5 那个 bug 之所以"必现"，是因为流程里设计了"存盘 → 关掉 → 重开"）。共享会话是另一条路：不关，就不需要重开。（B7）

### 2.8 装配体：判死 vs 分级承诺

| | 本方案 | 官方 | Varen |
|---|---|---|---|
| 装配 | "这条链路只出单个零件" | `workflows/assembly-product-build.md` 是 7 条 route 之一；product ops 级别 **METADATA_ONLY**（保留语义，不承诺等价原生装配特征） | 逐件建模 + 按 BOM 放置 + 报告零件对干涉，导出装配 STEP 与 `.vasm` |

**差异**：本方案把"SolidWorks 端不保证原生装配特征"直接说成了"不能做装配"。事实是：**装配语义能表达、能导 STEP、能查干涉，只是拿不到 SolidWorks 里那棵可拖动的装配树**。这个区别对"本科课题交付"是决定性的——能查到干涉就已经能写论文了。（B8）

### 2.9 视觉回路：无 vs 渲染回传

| | 本方案 | Varen | `lildebil0/solidworks-mcp` |
|---|---|---|---|
| 视觉 | 靠人打开 `.SLDPRT` 看；交付物里有 `.bmp` / `.png` 视图，但**不回传给模型** | `render_view` 把 iso/front/top 的**真实 PNG 作为图片内容回传**给多模态模型，"模型与用户看到同一张图" | PNG visual feedback |

**差异**：本方案已经**生成**了视图（`out/view_front.png`、`成品三视图.png`），但生成完就停在磁盘上，没有进入 Agent 的判断回路。差一步：把图读回来看。（B9）

### 2.10 工程管理：无版本控制 vs 软件项目纪律

| | 本方案 | 官方 core-rules |
|---|---|---|
| 版本控制 | 无 `.git`；交付目录里直接躺着 `__marimo__/` 缓存（`work\bookshelf\__marimo__\`… 共 100+ 文件） | **R11** `__marimo__/`、`.sca-editor/`、`out/` 进 `.gitignore`；**R12** 第一个文件就进 git，在**验证通过的里程碑**（不是时间点）提交，备选方向用分支 |
| 产物分层 | `.scadpkg` 和 `__marimo__` 缓存混放在 work 目录 | `.scadpkg` 是持久产物；STL/OBJ/MJCF 是一次性导出，**永不作源** |

**差异**：`02_实验日志.md` 用人工流水账承担了版本控制的职责，但它是散文，不可 diff、不可回滚。（B10）

### 2.11 失败处理：重试 vs 修拥有者 + 失败阻断交付

| | 本方案 | 官方 | Varen |
|---|---|---|---|
| 失败后 | "报错就读报错，不要重试同一个写法"（§14.5，方向对但只有一句） | **P5 repair the owner**：修被点名的参数、brief 字段或上游选择，**不修下游症状**；"Candidate-by-parameter enumeration loops are diagnosis debt" | 六类硬阻断：多实体/悬浮特征、特征契约与实测不符、未批准干涉、重放失败、BOM 不完整、门禁未过 → 生成结构化报告并可回滚 |
| 交付门禁 | 无（能存盘就算成） | Final delivery ⛔：证据包 + 产物清单 + 做过的假设 + **没跑的检查** | `production_ready` **恒为 `false`**，所有输出需人工工程复核 |

**差异**：Varen 宁可永远不宣称可生产，也要把"哪条没验"写出来。本方案的 `00_先读我` 写的是"✅ 能 / ❌ 不能"，是一个**结论清单**，没有"哪些没验"这一栏。（B11）

### 2.12 内部一致性：三份文档口径不一

| 位置 | 说法 |
|---|---|
| `00_先读我.md` L10–12 | "`CAD_AGENT.md` 把中间那一环补上了……**不靠训练模型，靠一份写死的操作手册**" |
| `01_研究报告.md` L14 | "**'嘴'还没接上**……把中文需求自动变成参数表这一步（也就是大模型那一层），还没有做" |
| `CAD_AGENT.md` L3–5 | "给任意一个 Agent 读的单一文件……你一个人把『听懂 → 定尺寸 → 写几何 → 跑』全做完" |

三处互相矛盾：`00` 说已补上，`01` 说大模型那层没做，`CAD_AGENT` 说一个 Agent 全做完。实际情况是第三种——**接的是通用 Agent（就是大模型），缺的是固定 API 集成与量化评测**。（B12）

---

## 3. 优化建议（位置 / 原文 / 改后）

> 改后内容可直接替换。**动 `CAD_AGENT.md` 前请先备份**（本条已按门禁执行：`C:\Users\user\Desktop\崩溃回退\_备份存档\CAD建模_文档_20261204-094858\`）。

### M1 · `CAD_AGENT.md` §5.5（L334–338）——重写算子边界

**位置**：`CAD_AGENT.md` L334–338

**原文**

```markdown
### 5.5 没有的算子（别试）

- `translate` / `rotate`：SDK 里没有简单的平移旋转算子。**所有几何都用绝对坐标摆好**，不要移动已有的体。真要用就用 `transform_rsolid(solid, matrix)`（4×4 矩阵），但能不碰就不碰。
- 圆角、倒角、抽壳、放样、扫掠：SDK 里有，但经过 SolidWorks 导出这条路**没有验证过**，别在这个流程里用。
- 草图类（`*_sketch_*`）：不支持，会直接抛错。
```

**改后**

````markdown
### 5.5 算子边界：分三类，别混着说

判定依据是 `simplecadapi\translator\solidworks_translator\capabilities.py` 的
`_GEOMETRY_OPS` / `_PRODUCT_OPS` 白名单。级别 `EMULATED` = 由生成的 COM 脚本重建。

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
不是报错。声明支持 ≠ 本机验证过；第一次用先做最小探针。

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
````

**依据**：B5（白名单实测）、B4（选边纪律）

---

### M2 · `CAD_AGENT.md` §11（L641–651）——把"做不了"改成"分级"

**位置**：`CAD_AGENT.md` L641–651

**原文**

```markdown
## 11. 做不了的（提前告诉用户，别硬做）

| 需求 | 为什么 |
|---|---|
| 弹簧、螺纹、螺旋线 | 执行器没有 helix 算子 |
| 自由曲面、放样、扫掠 | 未验证，不从这条路走 |
| 圆角、倒角、抽壳 | 需要选边，选边不稳 |
| 装配体、约束、运动 | 这条链路只出单个零件 |
| 材质、外观、质量 | 和几何无关 |
```

**改后**

```markdown
## 11. 能力分级：能做 / 能表达但不承诺 / 真不能

**A. 能做（白名单 EMULATED，本方案已含验证路径）**
- 圆角、倒角、抽壳、扫掠、放样、螺旋线
- 平移、旋转、镜像（`translate_shape` / `rotate_shape` / `mirror_shape`）
- 材质、外观、质量（`assign_material_rpart`、`set_body_appearance_rpart`、`measure_part_mass_rmassreport`）

**B. 能表达语义，但不承诺 SolidWorks 原生等价物（METADATA_ONLY）**
- 装配体、固定/转动/滑动约束、约束求解
  → 可以出装配语义、导 STEP、查干涉；**拿不到可拖动的原生装配特征树**。
  需要时走官方 `workflows/assembly-product-build.md`，别按单零件流程硬套。

**C. 真不能（会给用户错误期望，直接说）**
- `transform_rsolid` 矩阵变换（导出白名单外）
- 草图算子（44/46 被拒）——二维轮廓用显式边拼
- 自由曲面重建（无该级算子）

遇到 C，直接说"这条流水线做不了"；遇到 B，说清"能到什么程度"；遇到 A，
别因为"没试过"就拒绝——先做最小探针。
```

**依据**：B5、B8

---

### M3 · `CAD_AGENT.md` 新增 §9.10——把 `01_研究报告` §6.3 的经验升级成方法

**位置**：`CAD_AGENT.md` §9 末尾（当前 L620 之后新增）

**原文**：无（`CAD_AGENT.md` 完全没有选边纪律，这段经验只存在于 `01_研究报告.md` §6.3）

**改后**

````markdown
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
````

**依据**：B4

---

### M4 · `CAD_AGENT.md` §10（L622–637）——自检清单改成门禁

**位置**：`CAD_AGENT.md` L622–637

**原文**

````markdown
## 10. 自检：跑之前逐条过

```
□ 尺寸表里的每个数都换算成毫米了吗
□ 代码里的 radius 都是直径除以 2 吗
...（共 10 条）
```

十行全打勾，再去跑 `sca run`。
````

**改后**

```markdown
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
```

**依据**：B6

---

### M5 · `CAD_AGENT.md` §2（L199–203）——补假设台账与无人值守

**位置**：`CAD_AGENT.md` L199–203

**原文**

```markdown
### 规则

1. 一次最多问 5 条，编号列出，然后**停下来等回答**。
2. 不要自己编一个数然后继续。编出来的尺寸不会被发现，会建出一个错的零件。
3. 用户说"你看着办"的时候，才允许用常识默认值，并且**把默认值写出来**让他确认。
```

**改后**

```markdown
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
```

**依据**：B3

---

### M6 · `CAD_AGENT.md` §1（L26–28 附近）——加一条"官方 skill 已存在"的说明

**位置**：`CAD_AGENT.md` §1 开头

**原文**

```markdown
## 1. 环境：先自检，全 PASS 再动

**这一步不能跳。** 下面写的路径是本机的，换一台电脑一定不一样。每次开始干活前跑一遍 1.2 的脚本，哪一项 FAIL 就按 1.4 修。
```

**改后**

```markdown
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
```

**依据**：B1

---

### M7 · `01_研究报告.md` §6.1（L279）——把"没有任何草图算子"改成实测数字

**位置**：`01_研究报告.md` L279

**原文**

```markdown
**原因**：simplecadapi 的 SolidWorks 后端只支持一张"算子白名单"，里面**没有任何草图算子**。导出前会从结果节点往回遍历整条依赖链，只要碰到一个不支持的算子，整个模型就被拒。
```

**改后**

```markdown
**原因**：simplecadapi 的 SolidWorks 后端只支持一张"算子白名单"，草图算子在白名单里只剩两个
（`make_face_from_sketch_rface`、`make_wire_from_sketch_rwire`），而被 SolidWorks 导出拒绝的
有 **44 个**（实测 46 个草图算子中）。更关键的是：造 `Sketch` 对象的 `make_sketch_rsketch` 本身
就在被拒之列，所以剩下那两个也接不上——整条草图链是断的。导出前会从结果节点往回遍历整条
依赖链，只要碰到一个不支持的算子，整个模型就被拒。
```

**依据**：B5（实测 46/44/2）

---

### M8 · `01_研究报告.md` §8 / `00_先读我.md` §"能/不能"——把"未接大模型"改准确

**位置**：`01_研究报告.md` L14、L416

**原文（L14）**

```markdown
**"嘴"还没接上**：目前"要做什么零件"仍然由人写成参数表，程序照着建。把中文需求自动变成参数表这一步（也就是大模型那一层），还没有做。所以准确的说法是：**建模的执行端已经打通，自然语言的理解端还没接。**
```

**改后**

```markdown
**"嘴"接了，但没固定下来**：现在是把一句中文直接交给通用 Agent，由它按
`CAD_AGENT.md` 的流程问尺寸、写代码、跑通；中间那张参数表由 Agent 当场写，
不落盘、不进版本库。缺的不是"大模型"，是**固定接口**（每次都得粘一份手册）
和**量化评测**（同一句话跑十次，结果一不一致、特征树能不能编辑，没有数）。
所以准确的说法是：**端到端能跑通，但不可复现、不可度量。**
```

**依据**：B12

---

### M9 · `CAD_AGENT.md` 末尾新增 §15——交付报告模板

**位置**：`CAD_AGENT.md` 末尾（当前 L711 之后）

**原文**：无

**改后**

````markdown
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
````

**依据**：B11

---

### M10 · 目录层面——`__marimo__` 缓存与版本控制

**位置**：`E:\CAD建模\work\bookshelf\__marimo__\`（100+ 文件）、`work\table\__marimo__\`；仓库根目录

**原文**：交付目录里直接包含 `__marimo__/` 运行时缓存

**改后**

1. 在 `E:\CAD建模\` 建 `.gitignore`：

```gitignore
__marimo__/
.sca-editor/
work/*/pkg/
work/*/out/*.bmp
```

2. `git init` 并从当前状态起一次基线提交；
3. 以后**只在"一次验证通过"时提交**（不是"今天做完了"），message 写清改了什么、
   为什么改。

**依据**：B10

---

## 4. 原因：每处修改对应哪条比较

| 修改 | 对应的差异（第 2 节） | 具体理由 |
|---|---|---|
| **M1** 重写 §5.5 | 2.5 能力边界 | 白名单实测有 `make_fillet_rsolid` / `make_chamfer_rsolid` / `make_shell_rsolid` / `make_loft_rsolid` / `make_sweep_rsolid` / `make_helix_redge` / `make_translate_rshape` / `make_rotate_rshape` / `make_mirror_rshape`，而现文说这些"没有/别用"。原文还把 `translate_shape` 说成不存在（实测 `hasattr` 为 True）。**"我们没验证"和"SDK 不支持"是两件事**，写成后者会让代理在用户提需求时直接拒绝。 |
| **M2** 重写 §11 | 2.5、2.8 | §11 五条里有四条与白名单不符。其中"装配体"最要命：product ops 是 METADATA_ONLY，**能表达语义、能导 STEP、能查干涉**，只是不承诺原生装配特征。说成"只出单个零件"会让整条装配路线不被考虑。 |
| **M3** 新增 §9.10 | 2.4 几何选择 | `01_研究报告` §6.3 把这次攻关写成"解决了"，但解法是 `±(r−0.01)` 魔数窗口——正是官方列为**最后手段**的做法，且缺基数断言、缺渲染确认。经验没有进 `CAD_AGENT.md`，下一个 Agent 会从零再踩一遍。把经验升级成"三级选边 + 三条反模式"才能复用。 |
| **M4** 改 §10 | 2.6 验证 | 现清单是判断题（"吗"结尾），官方要求**门禁绑定产物**（P1）。判断题可以自欺，产物不行。另外补"每个布尔都要过门禁"——官方明确说"correct bounds and volume, one bad face"会活到下一步才爆。 |
| **M5** 改 §2 | 2.3 需求澄清 | 现规则只有"停下来等"一条路，没有无人值守分支。而"没人能回答"在本方案里是常态（批量建模）。官方用**假设台账**（值/依据/怎么改/什么检查能证伪）替代提问，把"没问"变成可追溯的产物。 |
| **M6** §1 加提示 | 2.1 知识载体 | 官方 skill 支持 **dsh**（`sca skill targets` 实测输出含 `dsh`），本机路径 `C:\Users\user\.agents\skills\simplecadapi`。本方案重写了一遍 711 行，结果边界更窄——**分工应该是"本文件管本机环境与坑，skill 管流程与规则"**。 |
| **M7** 改 §6.1 | 2.5 | "没有任何草图算子"过宽：实测是 46 个里 44 个被拒、2 个过白名单。结论（草图链断）不变，但数字要准确——这是会被评审逐字核的地方。 |
| **M8** 改"未接大模型" | 2.12 内部一致性 | `00_先读我` 说"已补上"、`01_研究报告` 说"还没做"、`CAD_AGENT` 说"一个 Agent 全做完"，三处矛盾。实际是第三种：接的是通用 Agent，缺的是固定接口与量化评测。**"未接大模型"会让导师误判课题进度**。 |
| **M9** 新增 §15 | 2.11 失败处理 | Varen 的 `production_ready` 恒为 `false`，每条交付都标"待人工复核"。本方案的"✅能/❌不能"是结论清单，**没有"哪些没验"这一栏**——而没验的恰恰是最容易被当成验过的。 |
| **M10** 加 .gitignore | 2.10 工程管理 | 官方 R11 明确 `__marimo__/` 不进版本库，R12 要求首个文件就进 git、按验证里程碑提交。当前 `work\bookshelf\__marimo__\` 有 100+ 缓存文件躺在交付目录里，且无任何版本控制。 |

---

## 5. 备选方向（各自适用条件与取舍）

### 备选 A：整体改用官方 skill，`CAD_AGENT.md` 缩成"本机环境页"

**做法**：`sca skill install` → `C:\Users\user\.agents\skills\simplecadapi`。`CAD_AGENT.md` 只保留 §1 环境自检、§8 跑法、§9 本机坑（ExitApp、WinError 32、视图缩放），其余删除并指向 skill。

- **适用条件**：课题以"建出零件"为目标，愿意跟随 SDK 版本走（skill 随包更新）。
- **换来**：7 条 route 全覆盖（单零件/装配/STEP 重建/扫描重建/图纸重建/工程图/导出）、400+ 精确 API 页、13 份纪律文件、官方维护。
- **放弃**：`CAD_AGENT.md` 作为"独立可交付物"的完整性——评审要看一份文档就能懂时，得同时给 skill 目录。另外 skill 是英文，中文交付物要额外翻译。
- **风险**：本方案对 SDK 打了 3 个本地补丁（`model.py`、`sketches.py`、`geometry_signature.py`），**官方 skill 描述的 API 可能与打过补丁的实际行为有出入**，需要逐条核。

### 备选 B：保留 `CAD_AGENT.md`，只做 M1–M5 的边界与验证修正

**做法**：不引入 skill，只改 §5.5 / §11 / §9.10 / §10 / §2。

- **适用条件**：时间紧、要保交付物形态不变、不想引入英文依赖。
- **换来**：改动量小（5 处），风险可控，边界立即变准。
- **放弃**：装配体、STEP 重建这些 route 仍然没有流程可循；711 行的结构问题不解决。
- **风险**：改完还是"另起炉灶的第二份说明书"，SDK 升级后又要手动追一遍。

### 备选 C：把课题重心从"建模执行"移到"评测基准"

**做法**：不再扩能力，转而做"同一句中文、N 个 Agent、M 次运行"的复现性实验，产出指标（成功率、特征树可编辑性、体积偏差、静默失败率）。

- **适用条件**：导师更看重"研究性"而非"功能多"；手上已有可用的执行端。
- **换来**：`01_研究报告` §7 那套体积/表面积交叉验证已经是很硬的地基，可以直接升级成基准；官方 README 里的 benchmark 口径（surface F1 @1mm、200 个开源硬件零件）可参照；**这是本科课题最可能出论文的切口**。
- **放弃**：不再新增建模能力，交付物看起来"没长大"。
- **风险**：需要定义"什么叫建对了"，而 `01_研究报告` §7 已经证明这件事本身就值得研究（包围盒偏大 5mm、顶点法偏小 1.5mm）。

### 备选 D：执行层换成共享 COM 会话（Hub 模式）

**做法**：参照 `just1step/solidworks-mcp`，起一个常驻 Hub 持有唯一 COM/STA 会话，建模脚本经它执行，不再每次 `Dispatch` + `ExitApp`。

- **适用条件**：要连续建多个零件、或要做交互式迭代。
- **换来**：§6.5 那个"关掉重开拿到正在死掉的进程"的坑**从根上消失**（不关就不需要重开），模型里的 20 次重试可以删掉。
- **放弃**：多一个常驻进程要管；崩溃后要重启 Hub 而不是重启脚本。
- **风险**：本方案现有脚本是"自包含、跑完退出"，改成 Hub 后部署形态变化较大，`06_环境补丁` 里的补丁要重新验证。

### 备选 E：加视觉回路（渲染回传）

**做法**：`out\view_front.png` 这类图不再只落盘，而是作为图片回传给 Agent，让它自己比对"这像不像用户要的书架"。

- **适用条件**：需求描述模糊（"做一个好看的架子"），文本判据不够。
- **换来**：把"主视图不对"这类返工提前到 Agent 自查阶段（本次对话就发生过一次）。
- **放弃**：每轮多一次多模态调用，成本和延迟上升；且渲染视角选择本身要定规则。
- **风险**：视觉相似**不能替代**严格几何比对（官方原文：visual similarity never replaces strict comparison where the contract requires it）。只能当补充证据。

---

## 6. 算子实测结果与残余风险

2026-12-08 在本机 SW2025 上把 §11 A 类列的算子逐项跑了一遍（探针：`work\probe_fillet\` 与 `work\probe_ops\<op>\`）。
判据是**同一模型在 OCCT 侧与 SolidWorks 导出 STEP 的体积/拓扑是否一致**，不是"跑完没报错"。

| 项 | 状态 | 影响 |
|---|---|---|
| `fillet_rsolid` | ✅ STEP **7804.696111**（手算同值，差 6e-12）、面 26（6+12+8）、bbox 20³、特征树 草图→拉伸→`Fillet`→`Scale` | 只覆盖"全棱等半径"；复杂零件选边未验 |
| `chamfer_rsolid` | ✅ STEP **7562.666667** 与 OCCT 一致；日志有一次 `equal_distance` 降级尝试 | 全棱 C2 |
| `sweep_rsolid` 平面路径 | ✅ STEP **1570.796327**、bbox [−5,5]×[0,20]×[−5,5] | **路径必须共面** |
| `sweep_rsolid` 垂直路径 | ❌ `Profile point lies outside its SolidWorks sketch plane`（偏离 20 mm） | 沿 Z 的直线路径失败 |
| `loft_rsolid` | ✅ STEP **4666.666667**；走 `Blend2TangentCompatibility` 回退签名 | 方→方 |
| `shell_rsolid` | ❌ `Geo selector did not match a stable candidate`——20³ 与 40×30×20 **两种零件都失败** | 不是对称性问题，是选面匹配本身不通 |
| `helix` + sweep | ❌ **静默错误**：STEP 168.976690 vs OCCT 207.150859（−18.4%）；`is_frenet=True` 版 −24.174346（**负体积**） | 有 `Helix`+`Sweep` 特征，几何却不对 |
| `translate_shape` | ✅ STEP 8000，bbox [90,110]×[−10,10]×[0,20] | 平移 +100 正确 |
| `rotate_shape` 45° | ✅ STEP 8000，bbox ±14.14 | 绕 z 转 45° 正确 |
| `mirror_shape` | ✅ STEP 8000，bbox [190,210] | 关于 x=100 镜像正确 |
| 装配体（`make_assembly_rassembly` 等 24 个 product ops）在本机能否导出 | **没跑**。级别是 METADATA_ONLY，含义是"保留语义、不承诺原生特征" | M2 的 B 类措辞已按此写；能不能导 STEP 需实测 |
| 官方 skill 与 3 个本地补丁是否一致 | **没核**。补丁改了 `model.py` / `sketches.py` / `geometry_signature.py`，skill 描述的是未打补丁的行为 | 备选 A 的最大风险；采用前要逐条对 `docs/api/` 与补丁后的实际签名 |
| `ql` / `ref` 在 2.3.0.post1 的 SolidWorks 链路上是否可用 | **没跑**。`ql.py` / `ref.py` 在包里，`capabilities.py` 有 `make_select_redge`，但 `ql` 谓词在导出后是否保留为稳定选择节点未验证 | M3 是方法论建议；落地前要探针验证 `ql.shared_boundary` 在 SolidWorks 侧的行为 |
| GitHub 上 `kilwizac/solidworks-api-mcp`、`lildebil0/solidworks-mcp`、`SOMA`、`cadquery-llm-skill` | **只读了搜索摘要**，没读 README | 2.7/2.9 的比较只用了 `just1step` 与 Varen 的全文，其余仅作"方向存在"的证据，未据此提改法 |

---

## 附：本文件引用的资料

- [`PhySpace/SimpleCADAPI`](https://github.com/PhySpace/SimpleCADAPI) — SDK 本体，[CADIR 论文](https://arxiv.org/abs/2608.00891) artifact，Apache-2.0
- [`vanyu0710/Varen-AI-CAD`](https://github.com/vanyu0710/Varen-AI-CAD) — 中文同类产品，门禁与失败阻断做得最完整
- [`just1step/solidworks-mcp`](https://github.com/just1step/solidworks-mcp) — SolidWorks COM 会话管理
- `kilwizac/solidworks-api-mcp` — SolidWorks API 14000+ 方法检索
- `lildebil0/solidworks-mcp` — build123d + PNG 视觉反馈
- [`Kai-Jungsthoefel/SOMA`](https://github.com/Kai-Jungsthoefel/SOMA) — CadQuery + coding agent 桌面
- `jmwright/cadquery-llm-skill` — 用 skill 文件教 LLM 理解 BRep

本机实测数据来自 `simplecadapi 2.3.0.post1`，路径 `C:\Users\user\nl-cad\.venv\Lib\site-packages\simplecadapi\`。
