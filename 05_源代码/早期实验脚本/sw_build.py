# -*- coding: utf-8 -*-
"""
Natural-Language CAD -> SolidWorks  (方案A/B 混合版)

流程：
    JSON spec  (相当于 LLM 从「给我做一张桌子」里抽出来的结构化参数)
      -> 几何构建
      -> SolidWorks 实体
      -> SLDPRT / STEP / PNG

注意：SW API 内部长度单位是 **米**。
"""
import json, os, sys, time
import win32com.client as win32
import pythoncom

OUT = r"C:\Users\user\nl-cad\out"
os.makedirs(OUT, exist_ok=True)

# ---------------------------------------------------------------- spec
DEFAULT_SPEC = {
    "part": "table",
    "units": "mm",
    "params": {"length": 1200, "width": 600, "height": 750,
               "top_thickness": 30, "leg_size": 60},
}


def load_spec():
    """argv[1] 可以是 JSON 字符串，也可以是 JSON 文件路径。"""
    if len(sys.argv) <= 1:
        return DEFAULT_SPEC
    a = sys.argv[1]
    if os.path.exists(a):
        with open(a, encoding="utf-8") as f:
            return json.load(f)
    return json.loads(a)

PLANE_ALIASES = {
    "top":   {"Top Plane", "上视基准面"},
    "front": {"Front Plane", "前视基准面"},
    "right": {"Right Plane", "右视基准面"},
}

M = 0.001  # mm -> m


# ---------------------------------------------------------------- helpers
def find_part_template(sw):
    cand = sw.GetUserPreferenceStringValue(8)
    if cand and os.path.exists(cand):
        return cand
    roots = [r"C:\ProgramData\SOLIDWORKS",
             os.path.join(os.environ.get("APPDATA", ""), "SOLIDWORKS"),
             r"E:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\data\templates"]
    hits = []
    for r in roots:
        if not r or not os.path.isdir(r):
            continue
        for dp, _dn, fns in os.walk(r):
            hits += [os.path.join(dp, f) for f in fns if f.lower().endswith(".prtdot")]
    if not hits:
        return ""
    for f in hits:
        if "gb_part" in os.path.basename(f).lower():
            return f
    return sorted(hits)[0]


def select_plane(model, kind):
    """按显示名找基准面（中文版 SW 名字是中文）并选中。"""
    wanted = PLANE_ALIASES[kind]
    for f in model.FeatureManager.GetFeatures(True):
        try:
            if f.Name.strip() in wanted:
                model.ClearSelection2(True)
                if f.Select2(False, 0):
                    return True
        except Exception:
            continue
    return False


def extrude(model, depth_mm, reverse=False):
    """按深度（mm）拉伸当前草图。方向由第 3 个参数 Dir 控制，Flip 在本版本无效。"""
    fm = model.FeatureManager
    f = fm.FeatureExtrusion3(
        True, False, reverse,                    # 单侧 / Flip(无效) / 方向
        0, 0, depth_mm * M, depth_mm * M,        # 终止条件 + 深度
        False, False, False, False, 0, 0,        # 拔模
        False, False, False, False,              # 偏移 / 到面
        True, True, True,                        # 合并 / 范围 / 自动选择
        0, 0, False)                             # 起始条件
    if f is None:
        raise RuntimeError("拉伸失败")
    return f


def rect(sm, x1, y1, x2, y2):
    sm.CreateCornerRectangle(x1 * M, y1 * M, 0.0, x2 * M, y2 * M, 0.0)


def bbox(model):
    """返回模型包围盒（mm），用来验证几何是不是真的按尺寸建出来了。"""
    try:
        b = model.GetPartBox(True)
        return [round(v / M, 1) for v in b]
    except Exception as e:
        return f"<unavailable: {e}>"


# ---------------------------------------------------------------- build
def build_table(model, p):
    L, W, H = p["length"], p["width"], p["height"]
    T, LG = p["top_thickness"], p["leg_size"]
    sm = model.SketchManager

    # 1) 桌面：上视基准面，向 +Y 拉伸 T  ->  占 y ∈ [0, T]
    assert select_plane(model, "top"), "选不中上视基准面"
    sm.InsertSketch(True)
    rect(sm, -L / 2, -W / 2, L / 2, W / 2)
    sm.InsertSketch(True)
    extrude(model, T)

    # 2) 四条腿：同一张草图四个矩形，向 -Y 拉伸 (H - T)  -> 占 y ∈ [-(H-T), 0]
    assert select_plane(model, "top"), "选不中上视基准面"
    sm.InsertSketch(True)
    hl, hw = L / 2, W / 2
    for x0, z0 in [(-hl, -hw), (hl - LG, -hw), (-hl, hw - LG), (hl - LG, hw - LG)]:
        rect(sm, x0, z0, x0 + LG, z0 + LG)
    sm.InsertSketch(True)
    extrude(model, H - T, reverse=True)

    model.ShowNamedView2("*Isometric", 7)
    model.ViewZoomtofit2()


# ---------------------------------------------------------------- main
def main():
    spec = load_spec()
    name = spec.get("part", "part")
    p = spec["params"]
    print("[0] spec:", json.dumps(spec, ensure_ascii=False), flush=True)

    pythoncom.CoInitialize()
    print("[1] 连接 SolidWorks ...", flush=True)
    sw = win32.Dispatch("SldWorks.Application")
    sw.Visible = True
    print("    revision:", sw.RevisionNumber, flush=True)

    tpl = find_part_template(sw)
    print("[2] 零件模板:", tpl, flush=True)
    if not tpl:
        raise RuntimeError("找不到 .prtdot 模板")

    model = sw.NewDocument(tpl, 0, 0, 0)
    if model is None:
        raise RuntimeError("NewDocument 返回 None")
    print("    新建文档:", model.GetTitle, flush=True)

    print("[3] 建模 ...", flush=True)
    t0 = time.time()
    build_table(model, p)
    print("    耗时 %.2fs" % (time.time() - t0), flush=True)
    print("    包围盒(mm):", bbox(model), flush=True)

    for ext in ("SLDPRT", "step"):
        path = os.path.join(OUT, f"{name}.{ext}")
        ok = model.SaveAs3(path, 0, 0)
        print(f"[4] 保存 {ext} -> ret={ok} exists={os.path.exists(path)}", flush=True)

    bmp = os.path.join(OUT, f"{name}.bmp")
    try:
        print("    截图 ->", model.SaveBMP(bmp, 1600, 1200), flush=True)
    except Exception as e:
        print("    截图失败:", e, flush=True)
    print("DONE", flush=True)


if __name__ == "__main__":
    try:
        main()
    except Exception:
        import traceback
        traceback.print_exc()
        sys.exit(1)
