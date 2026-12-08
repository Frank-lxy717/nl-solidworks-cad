# -*- coding: utf-8 -*-
"""从 sldworks.tlb 里列出 SldWorks 接口真正的导入相关方法。

避免再凭记忆猜方法名。
"""
import pythoncom

TLB = r"E:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\sldworks.tlb"

tl = pythoncom.LoadTypeLib(TLB)
print(f"类型数: {tl.GetTypeInfoCount()}")

KEYS = ("open", "load", "import", "doc")

for i in range(tl.GetTypeInfoCount()):
    try:
        name = tl.GetDocumentation(i)[0]
    except Exception:
        continue
    if name not in ("ISldWorks", "SldWorks"):
        continue
    ti = tl.GetTypeInfo(i)
    attr = ti.GetTypeAttr()
    print(f"\n=== 接口 {name}  方法数 {attr.cFuncs} ===")
    rows = []
    for j in range(attr.cFuncs):
        fd = ti.GetFuncDesc(j)
        try:
            fname = ti.GetNames(fd.memid)[0]
        except Exception:
            continue
        low = fname.lower()
        if any(k in low for k in KEYS) and "open" in low or low.startswith(("loadfile", "getimport", "opendoc")):
            params = []
            try:
                nparams = len(fd.params or ())
            except Exception:
                nparams = 0
            for k in range(nparams):
                try:
                    params.append(ti.GetNames(fd.memid)[k + 1])
                except Exception:
                    params.append("?")
            rows.append((fname, params))
    for fname, params in sorted(rows):
        print(f"  {fname}({', '.join(params)})")
