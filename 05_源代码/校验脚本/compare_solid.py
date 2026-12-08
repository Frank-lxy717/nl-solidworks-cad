"""Measure two STEP files as real BREP solids with OCC.

bbox via Bnd_Box on the shape, volume/area via GProp, topology counts via
TopExp_Explorer. Text-level CARTESIAN_POINT scraping is not used: it counts
curve control points and axis origins, which are not part of the solid.
"""

import sys

from OCP.Bnd import Bnd_Box
from OCP.BRep import BRep_Tool
from OCP.BRepBndLib import BRepBndLib
from OCP.BRepGProp import BRepGProp
from OCP.GProp import GProp_GProps
from OCP.IFSelect import IFSelect_RetDone
from OCP.STEPControl import STEPControl_Reader
from OCP.TopAbs import TopAbs_EDGE, TopAbs_FACE, TopAbs_SHELL, TopAbs_SOLID, TopAbs_VERTEX
from OCP.TopExp import TopExp_Explorer
from OCP.TopoDS import TopoDS


def load(path):
    reader = STEPControl_Reader()
    if reader.ReadFile(path) != IFSelect_RetDone:
        raise SystemExit(f"cannot read {path}")
    reader.TransferRoots()
    return reader.OneShape()


def count(shape, kind):
    exp = TopExp_Explorer(shape, kind)
    n = 0
    while exp.More():
        n += 1
        exp.Next()
    return n


def props(shape):
    g = GProp_GProps()
    BRepGProp.VolumeProperties_s(shape, g)
    volume = g.Mass()
    g2 = GProp_GProps()
    BRepGProp.SurfaceProperties_s(shape, g2)
    return volume, g2.Mass()


def box(shape):
    b = Bnd_Box()
    BRepBndLib.Add_s(shape, b)
    return b.Get()


def report(tag, path):
    shape = load(path)
    xmin, ymin, zmin, xmax, ymax, zmax = box(shape)
    volume, area = props(shape)
    print(f"{tag}  {path}")
    print(f"  bbox   x[{xmin:9.4f},{xmax:9.4f}]  y[{ymin:9.4f},{ymax:9.4f}]  z[{zmin:9.4f},{zmax:9.4f}]")
    print(f"  size   ({xmax-xmin:.4f}, {ymax-ymin:.4f}, {zmax-zmin:.4f})")
    print(f"  volume {volume:12.4f} mm^3   area {area:12.4f} mm^2")
    print(f"  solids {count(shape, TopAbs_SOLID)}  shells {count(shape, TopAbs_SHELL)}  "
          f"faces {count(shape, TopAbs_FACE)}  edges {count(shape, TopAbs_EDGE)}  "
          f"vertices {count(shape, TopAbs_VERTEX)}")
    return dict(box=(xmin, ymin, zmin, xmax, ymax, zmax), volume=volume,
                faces=count(shape, TopAbs_FACE))


a = report("OCCT   ", sys.argv[1])
b = report("SolidW ", sys.argv[2])

print("\n--- delta ---")
names = ("xmin", "ymin", "zmin", "xmax", "ymax", "zmax")
for i, name in enumerate(names):
    print(f"  {name:5s} {b['box'][i] - a['box'][i]:+10.4f} mm")
dv = b["volume"] - a["volume"]
print(f"  volume {dv:+12.4f} mm^3  ({dv / a['volume'] * 100.0:+.4f} %)")
print(f"  faces  {b['faces'] - a['faces']:+d}")
