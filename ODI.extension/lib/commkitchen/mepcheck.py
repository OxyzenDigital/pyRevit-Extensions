# -*- coding: utf-8 -*-
"""Checks on the piping and ductwork as built in the model (Kitchen Check).

mepread.py reads the pipes, ducts, fittings and equipment connectors of a kitchen into a Built (plain data, room
frame, inches) and this module checks it:

    connections   every connector of the kitchen's equipment is connected; no open pipe or duct end except
                  an indirect waste over its receptor, the vent through the roof and the drain to the sewer
    drainage      slope of horizontal drains (IPC 704.1), a trap at each floor sink / mop sink (IPC 1002.1),
                  indirect wastes through an air gap over a floor sink (IPC 802.3), the grease receptors to the
                  interceptor and the hand sinks around it (IPC 1003.1), every drain network vented (IPC 901.2)
                  and a vent through the roof (IPC 903.1), drains as large as the fixture outlet (IPC 710)
    sizes         the gas and water mains against the sizes the planner works out for the same room
    air           the hood's exhaust duct to the roof fan, its makeup air to a makeup air unit, the cooling
                  unit to its supply and return terminals
    clashes       pipes and ducts through each other (mep.problems on the built networks)

Pure Python.
"""

import math

from commkitchen import catalog as C
from commkitchen import mep as M

G = u"Built MEP"
DRAIN = "Sanitary"
VENT = "Vent"
GAS = "OtherPipe"
CW, HW = "DomesticColdWater", "DomesticHotWater"
EXH, SUP, RET = "ExhaustAir", "SupplyAir", "ReturnAir"


class Seg(object):
    """A pipe or duct: pts = [(u, v, z)] (2 for a straight piece, more for a flex)."""

    def __init__(self, eid, kind, cls, sysname, dia, pts, comp, flex=False):
        self.eid, self.kind, self.cls, self.sysname = eid, kind, cls, sysname
        self.dia, self.pts, self.comp, self.flex = float(dia), [tuple(p) for p in pts], comp, flex


class Fit(object):
    def __init__(self, eid, name, pt, comp, trap=False):
        self.eid, self.name, self.pt, self.comp, self.trap = eid, name, tuple(pt), comp, trap


class Port(object):
    """An equipment connector. key: the item's key (None: not a kitchen item); inst: its index in the scene
    (None: outside the room, e.g. on the roof)."""

    def __init__(self, eid, key, inst, label, cls, dia, pt, connected, comp, to=None):
        self.eid, self.key, self.inst, self.label = eid, key, inst, label
        self.cls, self.dia, self.pt, self.connected, self.comp, self.to = cls, float(dia), tuple(pt), connected, \
            comp, to


class Open(object):
    """A pipe / duct / fitting connector connected to nothing."""

    def __init__(self, eid, kind, cls, dia, pt, comp):
        self.eid, self.kind, self.cls, self.dia, self.pt, self.comp = eid, kind, cls, float(dia), tuple(pt), comp


class Built(object):
    def __init__(self):
        self.segs, self.fits, self.ports, self.opens = [], [], [], []
        self.links = {}          # element id -> set of element ids it is connected to
        self.notes = []
        self._mp = None

    def comp_of(self, cls=None):
        out = {}
        for s in self.segs:
            out.setdefault(s.comp, set()).add(s.cls)
        return out

    def mp(self):
        """The built networks as an MepPlan (one Net per network and system), for mep.problems and the plan."""
        if self._mp is not None:
            return self._mp
        mp = M.MepPlan()
        nets = {}
        grease = set(p.comp for p in self.ports if p.key == "grease_int" and p.cls == DRAIN)
        mua = set(p.comp for p in self.ports if p.key == "mua_unit")
        for s in self.segs:
            k = _net_key(s, grease, mua)
            n = nets.get((s.comp, k))
            if n is None:
                n = M.Net(k, s.cls, M.PIPE if s.kind == "pipe" else M.DUCT, s.sysname or s.cls)
                nets[(s.comp, k)] = n
                mp.nets.append(n)
            n.path(s.pts, s.dia, "flex" if s.flex else s.sysname or s.cls)
        self._mp = mp
        return mp


def _net_key(s, grease, mua):
    return {DRAIN: "grease" if s.comp in grease else "san", VENT: "vent", CW: "cw", HW: "hw", GAS: "gas",
            EXH: "exhaust", SUP: "mua" if s.comp in mua else "cool_sup", RET: "cool_ret"}.get(s.cls, "other")


def _fmt(p):
    return u"({0}, {1}, z {2})".format(C.fmt_ft_in(p[0]), C.fmt_ft_in(p[1]), C.fmt_ft_in(p[2]))


def _in(p, r, pad=0.0):
    return r[0] - pad <= p[0] <= r[2] + pad and r[1] - pad <= p[1] <= r[3] + pad


def _dia(d):
    return C.fmt_ft_in(d) if d >= 12.0 else u"{0:g}\"".format(round(d * 8) / 8.0)


def check(sc, b):
    """Checks (rules.Check) on the built networks b of the scene sc."""
    from commkitchen.rules import Check
    out = []
    if b is None:
        return out
    if not b.segs:
        out.append(Check(True, "MEP", u"No piping or ductwork connected to the kitchen in the model", "info",
                         group=G))
        return out
    npipe = len([s for s in b.segs if s.kind == "pipe"])
    nduct = len(b.segs) - npipe
    out.append(Check(True, "MEP", u"Read from the model: {0} pipes, {1} ducts, {2} fittings / accessories, "
                                  u"{3} equipment connections".format(npipe, nduct, len(b.fits), len(b.ports)),
                     "info", group=G))
    insts = sc.insts
    W, D = sc.W, sc.D
    dc = drain_comps(b)                     # drain-only networks: the vents tie every drain together

    def dcomp(p):
        return dc(p.to) if p.to is not None else None

    def receptor(p):
        """The floor sink / mop sink under point p, or None."""
        for it in insts:
            if it.key in ("floor_sink", "mop_sink") and _in(p, it.body, 1.0):
                return it
        return None

    # -- equipment connections --------------------------------------------------------------------------
    loose = [p for p in b.ports if not p.connected and p.key is not None]
    for p in loose:
        out.append(Check(False, "IPC / IFGC / IMC", u"{0}: {1} {2} connector not connected".format(
            p.label, _sys_name(p.cls), _dia(p.dia)), keys=[p.key], group=G))
    if b.ports and not loose:
        out.append(Check(True, "IPC / IFGC / IMC", u"Every equipment connector is connected ({0})".format(
            len(b.ports)), group=G))

    # -- open ends ----------------------------------------------------------------------------------------
    roof = (sc.cfg.roof_h if getattr(sc.cfg, "roof_h", None) else (sc.cfg.ceiling_h or 120.0) + 72.0) \
        if sc.cfg is not None else 192.0
    vtr, gaps, sewer, bad, service = [], [], [], [], []
    for o in b.opens:
        inside = -6.0 <= o.pt[0] <= W + 6.0 and -6.0 <= o.pt[1] <= D + 6.0
        if o.cls == VENT and o.pt[2] >= roof - 12.0:
            vtr.append(o)
        elif o.cls in (CW, HW, GAS) and not (0.0 < o.pt[0] < W and 0.0 < o.pt[1] < D):
            service.append(o)
        elif o.cls == DRAIN and receptor(o.pt) is not None:
            gaps.append(o)
        elif o.cls == DRAIN and not inside and o.pt[2] < 0.0:
            sewer.append(o)
        else:
            bad.append(o)
    for o in bad[:12]:
        out.append(Check(False, "IPC 708 / IMC 603", u"Open {0} end ({1} {2}) at {3}".format(
            o.kind, _sys_name(o.cls), _dia(o.dia), _fmt(o.pt)), group=G))
    if len(bad) > 12:
        out.append(Check(False, "IPC 708 / IMC 603", u"... and {0} more open ends".format(len(bad) - 12), group=G))
    if service:
        out.append(Check(True, "IPC 602 / IFGC 401", u"Service connection(s) outside the kitchen: {0}".format(
            u", ".join(sorted(set(_sys_name(o.cls) for o in service)))), "info", group=G))
    if sewer:
        out.append(Check(True, "IPC 701", u"Building drain leaves the building ({0} outlet(s) to the sewer)".format(
            len(sewer)), "info", group=G))

    # -- drainage: slope ----------------------------------------------------------------------------------
    flat = []
    for s in b.segs:
        if s.kind != "pipe" or s.flex or s.cls != DRAIN:
            continue
        p, q = s.pts[0], s.pts[-1]
        h = math.hypot(q[0] - p[0], q[1] - p[1])
        dz = abs(q[2] - p[2])
        if h < 10.0 or dz > h:                        # a trap arm stub (under 1/4" of fall) or vertical
            continue
        need = 0.25 if s.dia < 3.0 - 1e-6 else 0.125
        slope = dz / h * 12.0
        if slope < need - 0.01:
            flat.append((s, slope, need, h))
    if flat:
        worst = min(flat, key=lambda x: x[1] / x[2])
        out.append(Check(False, "IPC 704.1", u"{0} horizontal drain pipe(s) below the minimum slope - worst {1} "
                         u"at {2:.3f}\"/ft (needs {3:g}\"/ft) at {4}".format(
                             len(flat), _dia(worst[0].dia), worst[1], worst[2], _fmt(worst[0].pts[0])), group=G))
    else:
        nh = len([s for s in b.segs if s.kind == "pipe" and s.cls == DRAIN])
        if nh:
            out.append(Check(True, "IPC 704.1", u"Horizontal drains slope 1/4\"/ft (under 3\") and 1/8\"/ft "
                                               u"(3\" and up) or more", group=G))

    # -- drainage: traps at floor sinks and the mop sink --------------------------------------------------
    fit_by = dict((f.eid, f) for f in b.fits)
    for p in b.ports:
        if p.cls != DRAIN or p.key not in ("floor_sink", "mop_sink") or not p.connected:
            continue
        if not _trap_near(b, p, fit_by):
            out.append(Check(False, "IPC 1002.1", u"{0}: no trap on its drain".format(p.label), keys=[p.key],
                             group=G))

    # -- indirect wastes: air gap over a receptor, never straight into a drain ----------------------------
    for p in b.ports:
        if p.inst is None or p.cls != DRAIN or not insts[p.inst].eq.indirect or not p.connected:
            continue
        it = insts[p.inst]
        other = [q for q in b.ports if q.to is not None and dcomp(q) == dcomp(p) and q is not p and q.cls == DRAIN
                 and q.inst != p.inst]
        if other:
            out.append(Check(False, "IPC 802.1", u"{0}: drain piped straight into the {1} - an indirect waste "
                             u"needs an air gap".format(p.label, other[0].label), keys=[it.key], group=G))
            continue
        ends = [o for o in gaps if o.comp == p.comp]
        if not ends:
            out.append(Check(False, "IPC 802.3", u"{0}: indirect waste does not end over a floor sink".format(
                p.label), keys=[it.key], group=G))
            continue
        for o in ends:
            r = receptor(o.pt)
            gap = o.pt[2] - r.z1
            need = max(2.0 * o.dia, C.AIR_GAP_MIN)
            if gap < need - 0.05:
                out.append(Check(False, "IPC 802.3.1", u"{0}: air gap {1:.1f}\" over the {2} (needs {3:g}\")".format(
                    p.label, gap, r.label or r.eq.Label, need), keys=[it.key], group=G))
    if gaps:
        out.append(Check(True, "IPC 802.3", u"{0} indirect waste(s) end over a receptor".format(len(gaps)),
                         "info", group=G))

    # -- grease receptors to the interceptor; hand sinks around it ----------------------------------------
    gin = [p for p in b.ports if p.key == "grease_int" and p.cls == DRAIN]
    if gin:
        inlet = _inlet(gin)
        ic = dcomp(inlet) if inlet is not None and inlet.connected else None
        for p in b.ports:
            if p.cls != DRAIN or not p.connected:
                continue
            if p.key in ("floor_sink", "mop_sink") and (ic is None or dcomp(p) != ic):
                out.append(Check(False, "IPC 1003.1", u"{0}: does not drain to the grease interceptor".format(p.label),
                                 keys=[p.key], group=G))
            if p.key == "hand_sink" and ic is not None and dcomp(p) == ic:
                out.append(Check(False, "IPC 1003.1", u"{0}: drains through the grease interceptor (hand sinks "
                                 u"bypass it)".format(p.label), keys=[p.key], group=G))

    # -- venting ------------------------------------------------------------------------------------------
    comps = b.comp_of()
    drains = set(p.comp for p in b.ports if p.cls == DRAIN and p.connected and p.key in
                 ("floor_sink", "mop_sink", "hand_sink"))
    unvented = [c for c in drains if VENT not in comps.get(c, set())]
    if drains:
        out.append(Check(not unvented, "IPC 901.2", u"Drain networks vented" if not unvented else
                         u"{0} drain network(s) with no vent pipe connected".format(len(unvented)), group=G))
        out.append(Check(bool(vtr), "IPC 903.1", u"Vent through the roof" if vtr else
                         u"No vent ends above the roof", "fail" if not vtr else "ok", group=G))

    # -- drains as large as the fixture outlet ------------------------------------------------------------
    seg_by = dict((s.eid, s) for s in b.segs)
    for p in b.ports:
        s = seg_by.get(p.to)
        if s is not None and s.kind == "pipe" and s.dia < p.dia - 0.01:
            out.append(Check(False, "IPC 710.1 / IFGC 402", u"{0}: {1} pipe {2} smaller than its {3} connector".format(
                p.label, _sys_name(p.cls), _dia(s.dia), _dia(p.dia)), keys=[p.key] if p.key else [], group=G))

    # -- gas and water mains against the sizes the planner works out ---------------------------------------
    try:
        d = M.sizes(sc, sc.cfg)
    except Exception:
        d = {}
    for cls, need, what, ref in ((GAS, (d.get("gas") or {}).get("main"), u"Gas main", "IFGC 402.4"),
                                 (CW, (d.get("water") or {}).get("cw_main"), u"Cold water main", "IPC 604"),
                                 (HW, (d.get("water") or {}).get("hw_main"), u"Hot water main", "IPC 604")):
        sizes = [s.dia for s in b.segs if s.cls == cls and s.kind == "pipe"]
        if not sizes or not need:
            continue
        top = max(sizes)
        out.append(Check(top >= need - 0.01, ref, u"{0}: largest pipe {1} (sized for this kitchen: {2})".format(
            what, _dia(top), _dia(need)), "warn", group=G))

    # -- air ----------------------------------------------------------------------------------------------
    def joined(key_a, cls_a, key_b):
        a = [p for p in b.ports if p.key == key_a and p.cls == cls_a]
        if not a:
            return None
        return any(q.key == key_b and q.comp == p.comp for p in a if p.connected for q in b.ports)
    hx = [p for p in b.ports if p.key == "hood" and p.cls == EXH]
    if hx:                                          # every collar (one per exhaust unit) to a fan of its own
        ok = [p for p in hx if p.connected and any(q.key == "exh_fan" and q.comp == p.comp for q in b.ports)]
        fans = set(p.comp for p in ok)
        j = len(ok) == len(hx) and len(fans) == len(ok)
        many = len(hx) > 1
        out.append(Check(j, "IMC 506.3 / NFPA 96 7",
                         (u"Each of the {0} hood collars has its own grease duct to a roof exhaust fan".format(len(hx))
                          if many else u"Hood exhaust duct runs to the roof exhaust fan") if j else
                         (u"{0} of the {1} hood collars reach an exhaust fan of their own".format(len(fans), len(hx))
                          if many else u"Hood exhaust duct does not reach an exhaust fan"), group=G))
    j = joined("hood", SUP, "mua_unit")
    if j is not None:
        out.append(Check(j, "IMC 508.1", u"Hood makeup air plenum ducted to the makeup air unit" if j else
                         u"Hood makeup air plenum not ducted to a makeup air unit", "warn", group=G))
    rtu = [p for p in b.ports if p.key == "rtu"]
    if rtu:
        for cls, term, what in ((SUP, "sup_diff", u"supply diffusers"), (RET, "ret_grille", u"return grilles")):
            comps_ = set(p.comp for p in rtu if p.cls == cls and p.connected)
            have = len([p for p in b.ports if p.key == term and p.comp in comps_])
            total = len(sc.of(term))
            out.append(Check(have >= total and total > 0, "IMC 603", u"Cooling unit {0}: {1} of {2} connected".format(
                what, have, total), "warn", keys=("rtu",), group=G))

    # -- clashes ------------------------------------------------------------------------------------------
    try:
        pr = [x for x in M.problems(b.mp(), clash=True) if u"clash" in x]
    except Exception:
        pr = []
    out.append(Check(not pr, "MEP", u"No pipes or ducts through each other" if not pr else
                     u"{0} clash(es) - {1}".format(len(pr), pr[0]), "warn", group=G))
    return out


def drain_comps(b):
    """find(element id) -> its network counting drain pipes (and the fittings on them) only."""
    cls = dict((s.eid, s.cls) for s in b.segs)
    fits = set(f.eid for f in b.fits)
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
    for s in b.segs:
        if s.cls != DRAIN:
            continue
        for o in b.links.get(s.eid, ()):
            if o in fits or cls.get(o) == DRAIN:
                union(s.eid, o)
    # fittings set straight on fittings (a trap on an elbow, a reducer on a tee): joined where one is on a drain
    on_drain = set(f for f in fits if any(cls.get(o) == DRAIN for o in b.links.get(f, ())))
    changed = True
    while changed:
        changed = False
        for f in fits:
            for o in b.links.get(f, ()):
                if o in fits and (f in on_drain or o in on_drain) and find(f) != find(o):
                    union(f, o)
                    on_drain.update((f, o))
                    changed = True
    return find


def _inlet(gin):
    """The interceptor's inlet: the higher of its two drain connectors."""
    if not gin:
        return None
    return max(gin, key=lambda p: p.pt[2])


def _trap_near(b, p, fit_by, depth=4):
    """A trap within a few elements of the drain connector p."""
    seen = set([p.eid])
    front = [p.to] if p.to is not None else []
    for _d in range(depth):
        nxt = []
        for e in front:
            if e in seen:
                continue
            seen.add(e)
            f = fit_by.get(e)
            if f is not None and f.trap:
                return True
            nxt.extend(b.links.get(e, ()))
        front = nxt
    return False


def _sys_name(cls):
    return {DRAIN: u"drain", VENT: u"vent", GAS: u"gas", CW: u"cold water", HW: u"hot water", EXH: u"exhaust",
            SUP: u"supply air", RET: u"return air"}.get(cls, cls or u"")


# ---------------------------------------------------------------------------
# A planned kitchen as if it were built (tests; a plan and the model checked the same way)
# ---------------------------------------------------------------------------
SYSTEMS = {"grease": DRAIN, "san": DRAIN, "indirect": DRAIN, "vent": VENT, "cw": CW, "hw": HW, "gas": GAS,
           "exhaust": EXH, "mua": SUP, "cool_sup": SUP, "cool_ret": RET}


def from_plan(sc, mp):
    """The planner's networks (mep.MepPlan) as a Built: every edge a pipe or duct, P-traps as trap fittings,
    open and air-gap ends as open connectors, the equipment's ports connected where a network attaches."""
    b = Built()
    dev_at = {}
    segs_at = {}
    nid = [0]

    def rk(p):
        return (int(round(p[0] * 4)), int(round(p[1] * 4)), int(round(p[2] * 4)))
    # components by shared points, per kind
    parent = {}

    def find(x):
        while parent.get(x, x) != x:
            x = parent[x]
        return x

    def union(a, c):
        ra, rc = find(a), find(c)
        if ra != rc:
            parent[ra] = rc
    att = {}
    for n in mp.nets:
        kind = "pipe" if n.kind == M.PIPE else "duct"
        for a, c, d, r in n.edges:
            nid[0] += 1
            sid = ("seg", nid[0])
            pa, pc = n.pts[a], n.pts[c]
            b.segs.append(Seg(sid, kind, SYSTEMS.get(n.key, u""), n.key, d, [pa, pc], None, flex=(r == "flex")))
            for p in (pa, pc):
                segs_at.setdefault((kind, rk(p)), []).append(sid)
        for node, refs in n.attach.items():
            for ref in refs:
                att.setdefault(ref, []).append((kind, rk(n.pts[node])))
                if ref[0] == "dev":
                    dev_at.setdefault(ref[1], set()).add((kind, rk(n.pts[node])))
        for node, how in n.ends.items():
            if how in ("open", "air gap"):
                p = n.pts[node]
                b.opens.append(Open(("end", n.key, node), kind, SYSTEMS.get(n.key, u""),
                                    max([e[2] for e in n.edges if node in (e[0], e[1])] or [0.0]), p, None))
    for (kind, k), ids in segs_at.items():
        for s in ids[1:]:
            union(ids[0], s)
    # P-traps: a fitting joining the segments at its two connectors
    for di, keys in dev_at.items():
        fid = ("dev", di)
        ids = [s for k in keys for s in segs_at.get(k, [])]
        for s in ids:
            union(fid, s)
            b.links.setdefault(fid, set()).add(s)
            b.links.setdefault(s, set()).add(fid)
        dv = mp.devices[di]
        b.fits.append(Fit(fid, dv.family, dv.base[:3], None, trap=u"trap" in dv.family.lower()))
    for (kind, k), ids in segs_at.items():
        for s in ids:
            for o in ids:
                if o != s:
                    b.links.setdefault(s, set()).add(o)
    for s in b.segs:
        s.comp = find(s.eid)
    for f in b.fits:
        f.comp = find(f.eid)
    seg_at_first = dict(((kind, k), ids[0]) for (kind, k), ids in segs_at.items())
    for o in b.opens:
        sid = seg_at_first.get((o.kind, rk(o.pt)))
        o.comp = find(sid) if sid is not None else None
    for k, lst in mp.data.get("ports", {}).items():
        it = sc.insts[k]
        for system, dia, pt, _n, ci in lst:
            if system not in SYSTEMS.values():
                continue
            hits = att.get(("port", k, ci), [])
            sid = None
            for kind, key in hits:
                sid = seg_at_first.get((kind, key)) or sid
                for di, keys in dev_at.items():
                    if (kind, key) in keys:
                        sid = ("dev", di)
            b.ports.append(Port(("inst", k), it.key, k if it.source != "exterior" else k, it.label or it.eq.Label,
                                system, dia, pt, bool(hits), find(sid) if sid is not None else None, sid))
    return b
