# -*- coding: utf-8 -*-
"""Clearances drawn in the Revit views as temporary graphics (DirectContext3D): not model elements, so
nothing to place, group or clean up.

Clear floor spaces are dashed outlines on the floor with a faint fill; the selected item's clearances are
drawn stronger. Items that fail a check get a red box around their real volume (visible in plan and 3D).
(Revit / IronPython.)"""

import math

from pyrevit import DB
from pyrevit.revit import dc3dserver as dc3d

from adarestroom import layout as L
from adarestroom import roomscene as RS

LIFT = 0.25          # inches above the floor
DASH, GAP = 4.0, 3.0  # inches
COLORS = {
    "wc_clear": (59, 130, 246),
    "cfs": (202, 138, 4),
    "door": (239, 68, 68),
    "turning": (22, 163, 74),
    "fail": (220, 38, 38),
}
FAINT, STRONG = 235, 175      # DirectContext3D transparency: 0 opaque .. 255 invisible


def _col(rgb, alpha):
    return DB.ColorWithTransparency(rgb[0], rgb[1], rgb[2], alpha)


def _dashed(a, b, col, dash=DASH, gap=GAP):
    """Edges for a dashed segment between model points a, b."""
    ln = a.DistanceTo(b) * 12.0
    if ln < 1e-6:
        return []
    d = (b - a).Normalize()
    out, t = [], 0.0
    while t < ln:
        t1 = min(t + dash, ln)
        out.append(dc3d.Edge(a + d.Multiply(t / 12.0), a + d.Multiply(t1 / 12.0), col))
        t = t1 + gap
    return out


def _zone(pts, rgb, fill_alpha):
    """Flat polygon: faint fill (fan) + dashed outline."""
    up = DB.XYZ(0, 0, 1)
    fill = _col(rgb, fill_alpha)
    tris = [dc3d.Triangle(pts[0], pts[i], pts[i + 1], up, fill) for i in range(1, len(pts) - 1)]
    edge = _col(rgb, 0)
    edges = []
    for i in range(len(pts)):
        edges += _dashed(pts[i], pts[(i + 1) % len(pts)], edge)
    return dc3d.Mesh(edges, tris)


def _box(rr, r, z0, z1, rgb):
    """Solid outline of an item's volume (12 edges), no faces."""
    col = _col(rgb, 0)
    lo = [RS.frame_point(rr, u, v, z0) for u, v in ((r[0], r[1]), (r[2], r[1]), (r[2], r[3]), (r[0], r[3]))]
    hi = [RS.frame_point(rr, u, v, z1) for u, v in ((r[0], r[1]), (r[2], r[1]), (r[2], r[3]), (r[0], r[3]))]
    edges = []
    for i in range(4):
        edges.append(dc3d.Edge(lo[i], lo[(i + 1) % 4], col))
        edges.append(dc3d.Edge(hi[i], hi[(i + 1) % 4], col))
        edges.append(dc3d.Edge(lo[i], hi[i], col))
    return dc3d.Mesh(edges, [])


def _rect_pts(rr, r):
    return [RS.frame_point(rr, u, v, LIFT) for u, v in ((r[0], r[1]), (r[2], r[1]), (r[2], r[3]), (r[0], r[3]))]


def _circle_pts(rr, u, v, rad, n=36):
    return [RS.frame_point(rr, u + rad * math.cos(2 * math.pi * i / n), v + rad * math.sin(2 * math.pi * i / n), LIFT)
            for i in range(n)]


def meshes_for(rr, sel=None):
    """Meshes for one room read (roomscene.RoomRead). sel: the selected item key / 'door' / None."""
    if rr is None or not rr.ok or rr.scene is None:
        return []
    sc = rr.scene
    fails = [c for c in rr.checks if not c.ok and c.severity == "fail"]
    bad_items = set()
    for c in fails:
        bad_items |= set(c.keys or ())
    bad_zones = set(c.zone for c in fails if c.zone)
    out = []

    def zone(pts, rgb, owner):
        if owner in bad_zones:
            rgb = COLORS["fail"]
        out.append(_zone(pts, rgb, STRONG if (sel is not None and owner == sel) else FAINT))

    for inst, z, r in sc.zone_rects():
        zone(_rect_pts(rr, r), COLORS.get(z.name, COLORS["cfs"]), inst.key)
    if sc.door is not None:
        zone(_rect_pts(rr, sc.door["man"]), COLORS["door"], "door")
    if sc.turning is not None:
        u, v, rad = sc.turning
        zone(_circle_pts(rr, u, v, rad), COLORS["turning"], "turning")
    co = getattr(rr, "corridor", None)
    if co is not None and sc.door is not None:
        wall = sc.door["wall"]
        edges = []
        for a, z, hit, t_out in co["rays"]:
            reach = (hit + t_out) if hit is not None else (co["need"] + t_out)
            ok = hit is None or hit >= co["need"] - 0.01
            p0 = RS.frame_point(rr, *(L.wall_point(wall, a, -t_out, rr.W, rr.D) + (z,)))
            p1 = RS.frame_point(rr, *(L.wall_point(wall, a, -reach, rr.W, rr.D) + (z,)))
            col = _col(COLORS["turning"] if ok else COLORS["fail"], 0 if hit is not None else 120)
            edges += _dashed(p0, p1, col, 2.0, 2.0) if hit is None else [dc3d.Edge(p0, p1, col)]
        if edges:
            out.append(dc3d.Mesh(edges, []))
    for inst in sc.insts:
        if inst.key in bad_items and inst.body is not None:
            b = inst.body
            out.append(_box(rr, (b[0] - 0.5, b[1] - 0.5, b[2] + 0.5, b[3] + 0.5), inst.z0, inst.z1, COLORS["fail"]))
    return out


class Overlay(object):
    """One DirectContext3D server for the viewer; show(rr, sel) replaces what it draws."""

    def __init__(self, uidoc):
        self.uidoc = uidoc
        self.server = dc3d.Server(uidoc=uidoc, name="ODI Restroom clearances",
                                  description="ADA clearances of the room in the Restroom Check window")

    def show(self, rr, sel=None):
        self.server.meshes = meshes_for(rr, sel)
        self._refresh()

    def clear(self):
        self.server.meshes = []
        self._refresh()

    def close(self):
        try:
            self.server.meshes = []
            self.server.remove_server()
        finally:
            self._refresh()

    def _refresh(self):
        try:
            self.uidoc.RefreshActiveView()
        except Exception:
            pass
