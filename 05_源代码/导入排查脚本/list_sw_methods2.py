# -*- coding: utf-8 -*-
"""从 sldworks.tlb 里找出 ModelDocExtension / Body2 上和体积、质量、拓扑相关的方法。"""
import pythoncom

TLB = r"E:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\sldworks.tlb"
tl = pythoncom.LoadTypeLib(TLB)

WANT_IFACE = ("IModelDocExtension", "IBody2", "IMassProperty", "IMassProperty2")
WANT_NAME = ("mass", "volume", "area", "box", "face", "edge", "body")

for i in range(tl.GetTypeInfoCount()):
    try:
        name = tl.GetDocumentation(i)[0]
    except Exception:
        continue
    if name not in WANT_IFACE:
        continue
    ti = tl.GetTypeInfo(i)
    attr = ti.GetTypeAttr()
    print(f"\n=== {name}  (方法 {attr.cFuncs}) ===")
    seen = []
    for j in range(attr.cFuncs):
        fd = ti.GetFuncDesc(j)
        try:
            fname = ti.GetNames(fd.memid)[0]
        except Exception:
            continue
        if any(k in fname.lower() for k in WANT_NAME):
            seen.append(fname)
    for f in sorted(set(seen)):
        print("  ", f)
