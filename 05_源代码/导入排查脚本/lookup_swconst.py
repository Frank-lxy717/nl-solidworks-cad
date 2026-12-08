# -*- coding: utf-8 -*-
"""从 SolidWorks 的 swconst.tlb 里查出错误码的含义。

2097152 = 0x200000,是 OpenDoc6 返回的 errors 值。
不猜,直接读官方类型库里的枚举。
"""
import pythoncom

TLB = r"E:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\swconst.tlb"
TARGET = 2097152

tl = pythoncom.LoadTypeLib(TLB)
print(f"类型库: {TLB}")
print(f"类型数: {tl.GetTypeInfoCount()}")
print(f"查找值: {TARGET} (0x{TARGET:X})")
print()

hits = []
for i in range(tl.GetTypeInfoCount()):
    try:
        ti = tl.GetTypeInfo(i)
        enum_name = tl.GetDocumentation(i)[0]
        attr = ti.GetTypeAttr()
        if attr.typekind != pythoncom.TKIND_ENUM:
            continue
        for j in range(attr.cVars):
            vd = ti.GetVarDesc(j)
            try:
                name = ti.GetNames(vd.memid)[0]
            except Exception:
                continue
            val = vd.value
            if isinstance(val, tuple):
                val = val[0]
            if val == TARGET:
                hits.append((enum_name, name, val))
    except Exception:
        continue

print("=== 精确命中 ===")
for enum_name, name, val in hits:
    print(f"  {enum_name}.{name} = {val} (0x{val:X})")

print()
print("=== 相关枚举的全部成员（含 FileLoadError / Import 字样）===")
for i in range(tl.GetTypeInfoCount()):
    try:
        ti = tl.GetTypeInfo(i)
        enum_name = tl.GetDocumentation(i)[0]
        if not any(k in enum_name for k in ("FileLoadError", "Import", "FileType")):
            continue
        attr = ti.GetTypeAttr()
        if attr.typekind != pythoncom.TKIND_ENUM:
            continue
        print(f"\n[{enum_name}]")
        rows = []
        for j in range(attr.cVars):
            vd = ti.GetVarDesc(j)
            try:
                name = ti.GetNames(vd.memid)[0]
            except Exception:
                continue
            val = vd.value
            if isinstance(val, tuple):
                val = val[0]
            rows.append((val, name))
        for val, name in sorted(rows):
            mark = "  <<<< 命中" if val == TARGET else ""
            print(f"  {val:>10}  0x{val:X}".ljust(28) + name + mark)
    except Exception as ex:
        print(f"  [{i}] 读取失败: {type(ex).__name__}")
