"""Vertex-based bbox: immune to untrimmed periodic-surface extents."""

import sys

from OCP.BRep import BRep_Tool
from OCP.IFSelect import IFSelect_RetDone
from OCP.STEPControl import STEPControl_Reader
from OCP.TopAbs import TopAbs_VERTEX
from OCP.TopExp import TopExp_Explorer
from OCP.TopoDS import TopoDS


def vbox(path):
    r = STEPControl_Reader()
    if r.ReadFile(path) != IFSelect_RetDone:
        raise SystemExit(f"cannot read {path}")
    r.TransferRoots()
    pts = []
    e = TopExp_Explorer(r.OneShape(), TopAbs_VERTEX)
    while e.More():
        p = BRep_Tool.Pnt_s(TopoDS.Vertex_s(e.Current()))
        pts.append((p.X(), p.Y(), p.Z()))
        e.Next()
    lo = tuple(min(p[i] for p in pts) for i in range(3))
    hi = tuple(max(p[i] for p in pts) for i in range(3))
    return lo, hi


for tag, path in (("OCCT   ", sys.argv[1]), ("SolidW ", sys.argv[2])):
    lo, hi = vbox(path)
    print(f"{tag} min=({lo[0]:9.4f},{lo[1]:9.4f},{lo[2]:9.4f})  "
          f"max=({hi[0]:9.4f},{hi[1]:9.4f},{hi[2]:9.4f})  "
          f"size=({hi[0]-lo[0]:.4f},{hi[1]-lo[1]:.4f},{hi[2]-lo[2]:.4f})")
