# 自然语言 → SolidWorks 参数化建模

用一句中文零件描述，驱动 SolidWorks 2025 无人值守地建出**可编辑的参数化特征树**，并导出 `.SLDPRT` / `.STEP` / `.STL`。

> 本仓库是本科科研课题「自然语言驱动的 SolidWorks 参数化建模」的阶段交付。
> 执行端已打通并经过可复现验证；自然语言层以操作手册形式落地，尚未做量化评测。

## 能做什么

- 一句中文 → 一个 SolidWorks 原生零件，带完整特征树，可继续改参数
- 已实测可用的算子：拉伸、切除、布尔并/差/交、扫掠（**仅限平面路径**）、放样、圆角、倒角、平移、旋转、镜像
- 已实测不可用的算子：抽壳（选面匹配失败）、螺旋线扫掠（几何错误）、草图算子（46 个中 44 个不被后端支持）、矩阵变换

以上"可用/不可用"均是本机 SolidWorks 2025 上的实测结论，判据是**导出体积与理论值是否一致**，不是"跑完没报错"。

## 这台机器需要什么

| 组件 | 版本 |
|---|---|
| SolidWorks | 2025 SP04（COM 接口 33.4.0） |
| Python | 3.12（独立虚拟环境） |
| simplecadapi | 2.3.0.post1 |
| marimo | 0.26.0 |
| pywin32 | 312 |

安装：

```bash
python -m venv .venv
.venv\Scripts\python.exe -m pip install -U pip simplecadapi
```

SolidWorks 需与本脚本运行在同一个桌面登录会话中（塞进服务或计划任务时 COM 连不上）。

## 快速开始

1. 按 `CAD_AGENT.md` 的 §1.2 跑一次环境自检，全部 PASS 再继续；
2. 参照 §6 的 notebook 模板写 `part.py`；
3. 依次执行：

```powershell
sca run part.py --out pkg\part.scadpkg
sca export pkg\part.scadpkg --format step --format stl --format solidworks-script --output-dir out
# 把 out\part.solidworks.py 里的 OUTPUT_PATH 改成 out\part.step，然后：
python out\part.solidworks.py
```

产物在 `out\` 下：`part.SLDPRT`（原生，带特征树）、`part.step`、`part.stl`。

## 目录

```
CAD_AGENT.md          给任意一个 Agent 读的操作手册（环境自检 / 建模流程 / 门禁 / 坑位）
01_研究报告.md         主报告：做了什么、学到什么、卡在哪
02_实验日志.md         每一次实验的流水账，成功和失败都记
03_名词解释.md         CAD 术语的大白话解释
07_GitHub对标与方案优化.md  同类项目检索、逐项比较与改法
08_阶段进度报告.md     面向学校/导师的阶段进展汇报
04_成品/              做出来的零件（U 形电机连杆、书桌）
05_源代码/            零件源码、导出脚本、校验脚本、探针
06_环境补丁/          对 simplecadapi 的 3 处本地修改（含说明）
work/                 各零件的建模工作区与实测探针
```

## 实测数据

| 项目 | 结果 |
|---|---|
| U 形连杆外形 | 110 × 17.5 × 30 mm，体积 14409.55 mm³ |
| 两套内核交叉验证 | 体积差 0.0013%，表面积差 0.0005% |
| 圆角（全棱 R2） | 体积 7804.696111 mm³，与手算一致；SLDPRT 里是原生 `Fillet` |
| 扫掠（平面路径） | 体积 1570.796327 mm³，与理论值一致 |
| 算子可用性实测 | 10 个用例：7 通过、2 失败、1 有条件 |

## 已知限制

- **依赖本地补丁**：`06_环境补丁/` 里的 3 处修改不在官方代码中，重新安装 simplecadapi 会被覆盖；
- **只输出单个零件**：装配体与约束尚未验证；
- **部分算子不可用**：抽壳、螺旋线，见上；
- **文档中的路径**是原开发机上的示例（`E:\CAD建模`、`C:\Users\user`），换机器时要按实际路径改。

## 许可

本仓库自有代码与文档采用 MIT 许可，见 [LICENSE](LICENSE)。

`06_环境补丁/` 下的文件源自 [SimpleCADAPI](https://github.com/PhySpace/SimpleCADAPI)（Apache-2.0），仅作本地修改留档，版权归原作者。
