"""Where does y = -17.64 come from? Inspect vertices and per-face extents."""

import sys
from collections import Counter

from OCP.BRep import BRep_Tool
from OCP.BRepBndLib import BRepBndLib
from OCP.Bnd import Bnd_Box
from OCP.IFSelect import IFSelect_RetDone
from OCP.STEPControl import STEPControl_Reader
from OCP.TopAbs import TopAbs_FACE, TopAbs_VERTEX
from OCP.TopExp import TopExp_Explorer
from OCP.TopoDS import TopoDS

reader = STEPControl_Reader()
if reader.ReadFile(sys.argv[1]) != IFSelect_RetDone:
    raise SystemExit("cannot read")
reader.TransferRoots()
shape = reader.OneShape()

ys = []
exp = TopExp_Explorer(shape, TopAbs_VERTEX)
while exp.More():
    v = TopoDS.Vertex_s(exp.Current())
    p = BRep_Tool.Pnt_s(v)
    ys.append((p.Y(), p.X(), p.Z()))
    exp.Next()

ys.sort()
print(f"vertices={len(ys)}")
print("lowest 8 by y:")
for y, x, z in ys[:8]:
    print(f"   y={y:9.4f}  x={x:9.4f}  z={z:9.4f}")
print("highest 3 by y:")
for y, x, z in ys[-3:]:
    print(f"   y={y:9.4f}  x={x:9.4f}  z={z:9.4f}")

low = Counter(round(y, 2) for y, _, _ in ys if y < 2.0)
print("vertex y histogram below 2.0:", dict(sorted(low.items())))

# per-face bbox: how many faces dip below y=0, and what are they?
exp = TopExp_Explorer(shape, TopAbs_FACE)
below = []
while exp.More():
    f = TopoDS.Face_s(exp.Current())
    b = Bnd_Box()
    BRepBndLib.Add_s(f, b)
    xmin, ymin, zmin, xmax, ymax, zmax = b.Get()
    if ymin < 0.0:
        surf = BRep_Tool.Surface_s(f)
        below.append((round(ymin, 3), round(xmin, 2), round(xmax, 2),
                      round(zmin, 2), round(zmax, 2), surf.DynamicType().Name()))
    exp.Next()

print(f"faces with bbox below y=0: {len(below)}")
for row in below[:15]:
    print("   ymin=%8.3f  x[%7.2f,%7.2f]  z[%7.2f,%7.2f]  %s" % row)
