# -*- coding: utf-8 -*-
"""Read the piping and ductwork built for a kitchen into a mepcheck.Built (Revit / IronPython).

Starting from the kitchen's items (and any pipe or duct over the room), it follows the connectors through pipes,
ducts, flex, fittings and accessories to the equipment at the other end - the grease interceptor outside, the
fans and units on the roof - without crossing through equipment (a sink's hot and cold stay apart) and not more
than REACH from the room (a building's mains are not walked). Points are in the room frame (inches, z above the
level), the same frame as the scene.
"""

from Autodesk.Revit.DB import (
    BuiltInCategory,
    ConnectorType,
    Domain,
    FamilyInstance,
    FilteredElementCollector,
    MEPCurve,
)

from commkitchen import catalog as C
from commkitchen import mepcheck as MC
from odishared import params as P

IN = 1.0 / 12.0
REACH = 600.0                       # inches beyond the room (plan) the walk goes
LIMIT = 6000                        # elements at most
FITTING_CATS = ("OST_PipeFitting", "OST_DuctFitting", "OST_PipeAccessory", "OST_DuctAccessory",
                "OST_PlumbingEquipment_Fitting")


def _cat_ids():
    out = set()
    for n in FITTING_CATS:
        bic = getattr(BuiltInCategory, n, None)
        if bic is not None:
            out.add(int(bic))
    return out


def _cat(e):
    try:
        return e.Category.Id.Value if hasattr(e.Category.Id, "Value") else e.Category.Id.IntegerValue
    except Exception:
        return None


def _eid(e):
    i = e.Id
    try:
        return i.Value
    except AttributeError:
        return i.IntegerValue


def _conns(e):
    try:
        cm = e.ConnectorManager
    except Exception:
        cm = None
    if cm is None:
        try:
            cm = e.MEPModel.ConnectorManager
        except Exception:
            cm = None
    if cm is None:
        return []
    out = []
    for c in cm.Connectors:
        try:
            if c.ConnectorType == ConnectorType.Logical:
                continue
            if c.Domain not in (Domain.DomainPiping, Domain.DomainHvac):
                continue
        except Exception:
            continue
        out.append(c)
    return out


def _refs(c, e):
    out = []
    try:
        for r in c.AllRefs:
            o = r.Owner
            if o is None or o.Id == e.Id or r.ConnectorType == ConnectorType.Logical:
                continue
            if not isinstance(o, (MEPCurve, FamilyInstance)):
                continue                      # the logical system
            out.append(o)
    except Exception:
        pass
    return out


def _cls_conn(c):
    try:
        if c.Domain == Domain.DomainPiping:
            return str(c.PipeSystemType)
        return str(c.DuctSystemType)
    except Exception:
        return u""


def _cls_curve(doc, e, conns):
    try:
        sysm = e.MEPSystem
        if sysm is not None:
            st = doc.GetElement(sysm.GetTypeId())
            return str(st.SystemClassification), st.Name if hasattr(st, "Name") else u""
    except Exception:
        pass
    for c in conns:
        k = _cls_conn(c)
        if k and k not in ("UndefinedSystemType", "Undefined"):
            return k, u""
    return u"", u""


def _dia(c):
    try:
        if str(c.Shape) == "Round":
            return c.Radius * 2.0 / IN
        return max(c.Width, c.Height) / IN
    except Exception:
        return 0.0


def _curve_dia(e, conns):
    for c in conns:
        d = _dia(c)
        if d > 0:
            return d
    return 0.0


def _onto(q, a, b):
    """q projected onto the segment a-b."""
    d = [b[k] - a[k] for k in range(3)]
    L2 = sum(x * x for x in d)
    if L2 < 1e-9:
        return a
    t = max(0.0, min(1.0, sum((q[k] - a[k]) * d[k] for k in range(3)) / L2))
    return tuple(a[k] + t * d[k] for k in range(3))


def read(doc, room, fr, sc):
    """The kitchen's built networks (mepcheck.Built)."""
    b = MC.Built()
    lvl = fr.level.Elevation

    def uvz(p):
        u, v = fr.to_uv(p)
        return (u, v, (p.Z - lvl) / IN)

    def near_room(p):
        u, v, _z = uvz(p)
        return -REACH <= u <= sc.W + REACH and -REACH <= v <= sc.D + REACH

    by_id = {}
    for k, it in enumerate(sc.insts):
        if it.elem_id is not None:
            by_id[it.elem_id] = k
    fit_cats = _cat_ids()

    # seeds: the kitchen's items, and pipes / ducts over the room
    seeds = []
    for k, it in enumerate(sc.insts):
        if it.elem_id is None:
            continue
        try:
            from commkitchen import builder as B
            e = doc.GetElement(B.eid(it.elem_id))
        except Exception:
            e = None
        if e is not None:
            seeds.append(e)
    from commkitchen import builder as B
    other = B.others(room)                          # a neighbour's sewer can pass below this room
    from Autodesk.Revit.DB.Plumbing import Pipe, FlexPipe
    from Autodesk.Revit.DB.Mechanical import Duct, FlexDuct
    for cls in (Pipe, Duct, FlexDuct, FlexPipe):
        for e in FilteredElementCollector(doc).OfClass(cls).WherePasses(fr.around(sc.W, sc.D, 24.0)):
            bb = e.get_BoundingBox(None)
            if bb is None:
                continue
            u, v, _z = uvz((bb.Min + bb.Max) * 0.5)
            if -24.0 <= u <= sc.W + 24.0 and -24.0 <= v <= sc.D + 24.0 and not other(e):
                seeds.append(e)

    # walk
    seen = {}
    queue = list(seeds)
    while queue and len(seen) < LIMIT:
        e = queue.pop()
        i = _eid(e)
        if i in seen:
            continue
        seen[i] = e
        is_equip = isinstance(e, FamilyInstance) and _cat(e) not in fit_cats
        for c in _conns(e):
            for o in _refs(c, e):
                b.links.setdefault(i, set()).add(_eid(o))
                b.links.setdefault(_eid(o), set()).add(i)
                if is_equip:
                    if _eid(o) not in seen:
                        queue.append(o)           # from equipment out into its pipes only
                    continue
                if _eid(o) in seen:
                    continue
                try:
                    if not near_room(o.Location.Point if hasattr(o.Location, "Point") else
                                     o.Location.Curve.GetEndPoint(0)):
                        continue
                except Exception:
                    pass
                queue.append(o)
    if queue:
        b.notes.append(u"Piping read stopped at {0} elements".format(LIMIT))

    # components: union through everything except equipment
    parent = {}

    def find(x):
        while parent.get(x, x) != x:
            parent[x] = parent.get(parent[x], parent[x])
            x = parent[x]
        return x

    def union(a, c):
        ra, rc = find(a), find(c)
        if ra != rc:
            parent[ra] = rc
    equip = set(i for i, e in seen.items() if isinstance(e, FamilyInstance) and _cat(e) not in fit_cats)
    for i, nb in b.links.items():
        if i in equip or i not in seen:
            continue
        for j in nb:
            if j not in equip and j in seen:
                union(i, j)

    centres = {}
    for i, e in seen.items():
        if isinstance(e, FamilyInstance) and i not in equip:
            try:
                centres[i] = uvz(e.Location.Point)
            except Exception:
                pass
    # fittings joined straight to fittings (a tee on an elbow, a reducer on a tee) meet at one point
    fpar = {}

    def froot(x):
        while fpar.get(x, x) != x:
            x = fpar[x]
        return x
    for i in centres:
        for j in b.links.get(i, ()):
            if j in centres and froot(i) != froot(j):
                fpar[froot(i)] = froot(j)
    for i in list(centres):
        r = froot(i)
        if r != i:
            centres[i] = centres[r]
    # a takeoff sits on the side of a straight duct or pipe, not at its end: put it on that piece's axis and
    # split the piece there, so the branch it feeds meets the main at a joint
    taps = {}
    for i in list(centres):
        for j in b.links.get(i, ()):
            e = seen.get(j)
            if e is None or not isinstance(e, MEPCurve) or type(e).__name__ in ("FlexDuct", "FlexPipe"):
                continue
            ends = set()
            for c in _conns(e):
                if c.ConnectorType == ConnectorType.End:
                    ends.update(_eid(x) for x in _refs(c, e))
            if i in ends:
                continue
            try:
                p0 = uvz(e.Location.Curve.GetEndPoint(0))
                p1 = uvz(e.Location.Curve.GetEndPoint(1))
            except Exception:
                continue
            q = _onto(centres[i], p0, p1)
            centres[i] = q
            taps.setdefault(j, []).append(q)

    for i, e in seen.items():
        conns = _conns(e)
        if isinstance(e, MEPCurve):
            cls, sname = _cls_curve(doc, e, conns)
            flex = type(e).__name__ in ("FlexDuct", "FlexPipe")
            kind = "pipe" if type(e).__name__ in ("Pipe", "FlexPipe") else "duct"
            try:
                pts = [uvz(p) for p in e.Points] if flex else \
                    [uvz(e.Location.Curve.GetEndPoint(0)), uvz(e.Location.Curve.GetEndPoint(1))]
            except Exception:
                continue
            # ends at the centre of the fitting they join (so the networks meet at points)
            for c in conns:
                if c.ConnectorType != ConnectorType.End:
                    continue
                o = [x for x in _refs(c, e) if _eid(x) in centres]
                q = uvz(c.Origin)
                k = 0 if _d(pts[0], q) <= _d(pts[-1], q) else len(pts) - 1
                if o:
                    pts[k] = centres[_eid(o[0])]
                if not c.IsConnected:
                    b.opens.append(MC.Open(i, kind, cls, _dia(c), q, find(i)))
            if i in taps and not flex:
                pts = [pts[0]] + sorted(taps[i], key=lambda q: _d(pts[0], q)) + [pts[-1]]
            b.segs.append(MC.Seg(i, kind, cls, sname, _curve_dia(e, conns), pts, find(i), flex=flex))
        elif i not in equip:
            name = _fam_name(e)
            low = name.lower()
            b.fits.append(MC.Fit(i, name, centres.get(i, (0.0, 0.0, 0.0)), find(i), trap=u"trap" in low))
            for c in conns:
                if not c.IsConnected:
                    b.opens.append(MC.Open(i, "fitting", _cls_conn(c), _dia(c), uvz(c.Origin), find(i)))
        else:
            k = by_id.get(i)
            name = _fam_name(e)
            key = (P.get_text(e, P.ITEM_KEY) or u"").strip()
            if key not in C.EQUIP:
                key = C.recognize(name) if k is None else sc.insts[k].key
            if k is not None:
                label = sc.insts[k].label or sc.insts[k].eq.Label
            elif key in C.EQUIP:
                label = C.EQUIP[key].Label
            else:
                label = name.split(u" : ")[0]
            for c in conns:
                to = [x for x in _refs(c, e)]
                tid = _eid(to[0]) if to else None
                b.ports.append(MC.Port(i, key, k, label, _cls_conn(c), _dia(c), uvz(c.Origin), c.IsConnected,
                                       find(tid) if tid is not None else None, tid))
    return b


def _d(p, q):
    return ((p[0] - q[0]) ** 2 + (p[1] - q[1]) ** 2 + (p[2] - q[2]) ** 2) ** 0.5


def _fam_name(e):
    try:
        from Autodesk.Revit.DB import Element
        return u"{0} : {1}".format(e.Symbol.FamilyName, Element.Name.__get__(e.Symbol))
    except Exception:
        try:
            return e.Name
        except Exception:
            return u""
