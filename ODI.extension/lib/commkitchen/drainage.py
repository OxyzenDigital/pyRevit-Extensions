# -*- coding: utf-8 -*-
"""Drainage by fixture units: what each fixture puts on the drains, the floor sinks it needs, and the pipe and vent
sizes those loads take. Pure Python, shared by the layout (how many floor sinks, where), the MEP plan (pipe sizes)
and the rules (the numbers shown).

    DFU of a fixture outlet     eq.dfu (catalog default IPC Table 709.1 / 709.2; a prepared family carries its own,
                                and an ODI family has it as its ODI DFU type parameter)
    floor sink (receptor)       IPC 709.4: carries the DFU of what discharges to it, not less than its own value;
                                a 12"x12" half-grate sink takes FS_LINES indirect lines on its open half, and every
                                outlet it takes stands within FS_REACH of it (the indirect pipe stays short, IPC 802.2)
    combination waste and vent  IPC 915.2.2 (IPC 2018/2021: 912.3) by DFU; its dry vent and the other vents: half the
                                required drain diameter, 1-1/4" min (IPC 906.2 / 915.2.4)
    horizontal branch           IPC Table 710.1(2);  building drain IPC Table 710.1(1) at 1/4" per ft
"""

import math

from commkitchen import catalog as C
from commkitchen import sprites as S

FS_LINES = 4                 # indirect lines a 12"x12" half-grate floor sink takes (open half, air gaps apart)
FS_REACH = 24.0              # in: bowl outlet to its floor sink centre, in plan (short indirect pipe)
FS_OUTLET = 3.0              # floor sink outlet / trap (the ODI family and P-trap)
NOMINAL = (1.25, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0, 8.0)

# IPC Table 710.1(2): horizontal fixture branch, max DFU by size
BRANCH_DFU = ((1.25, 1), (1.5, 3), (2.0, 6), (2.5, 12), (3.0, 20), (4.0, 160), (5.0, 360), (6.0, 620), (8.0, 1400))
# IPC Table 710.1(1): building drain / sewer at 1/4" per ft, max DFU by size
DRAIN_DFU = ((2.0, 24), (2.5, 31), (3.0, 42), (4.0, 216), (5.0, 480), (6.0, 840), (8.0, 1920))
# IPC Table 915.2.2: combination waste and vent pipe, (size, DFU to a horizontal branch, DFU to the building drain)
CWV_DFU = ((2.5, 6, 26), (3.0, 12, 31), (4.0, 20, 50), (5.0, 160, 250), (6.0, 360, 575))


def size_for(table, dfu, col=1):
    """Smallest size in `table` that carries `dfu` (the largest when none does)."""
    for row in table:
        if dfu <= row[col] + 1e-9:
            return row[0]
    return table[-1][0]


def capacity(table, size, col=1):
    """DFU a size carries in `table` (0 below the table's smallest)."""
    got = 0
    for row in table:
        if row[0] <= size + 1e-9:
            got = row[col]
    return got


def vent_size(drain_req, length_ft=0.0):
    """IPC 906.2: half the required drain diameter, 1-1/4" min; one size up past 40 ft developed length."""
    half = max(drain_req / 2.0, 1.25)
    v = next((n for n in NOMINAL if n >= half - 1e-9), NOMINAL[-1])
    if length_ft > 40.0:
        v = next((n for n in NOMINAL if n > v + 1e-9), v)
    return v


def dfu_of(text, default):
    """The DFU an ODI DFU text gives ("2", "2 DFU"), else default."""
    try:
        v = float(u"{0}".format(text).replace(u"DFU", u"").strip())
        return v if v >= 0.0 else default
    except Exception:
        return default


def eq_dfu(eq):
    """DFU of one drain outlet of the item (eq, or a placed item: its family's own ODI DFU first)."""
    own = getattr(eq, "dfu_own", None)
    if own is not None:
        return float(own)
    eq = getattr(eq, "eq", eq)
    return float(getattr(eq, "dfu", None) if getattr(eq, "dfu", None) is not None else C.DFU.get(eq.key, 0.0))


def outlet_offsets(eq, w=None):
    """Along offsets (from the item's centre) of its drain outlets: a 3-compartment sink one under every bowl, the
    bowls between its drainboards, so a longer sink spreads them; the others one."""
    w = float(w or eq.w)
    n = int(getattr(eq, "bowls", 1) or 1) if eq.key == "three_comp" else 1
    if n <= 1:
        return [0.0]
    b = C.bowl_width(eq, w)
    span = b * n
    return [-span / 2.0 + b * (i + 0.5) for i in range(n)]


def fixture_dfu(it_or_eq):
    """DFU of the whole fixture: every outlet."""
    eq = getattr(it_or_eq, "eq", it_or_eq)
    w = getattr(it_or_eq, "w", None)
    return eq_dfu(it_or_eq) * len(outlet_offsets(eq, w))


def fs_dfu_max():
    """DFU one floor sink takes: what its outlet carries as a horizontal branch (IPC Table 710.1(2))."""
    return capacity(BRANCH_DFU, FS_OUTLET)


def groups(eq, w=None):
    """The outlets split into the floor sinks they need: [[offset, ...], ...] - enough sinks for the lines (FS_LINES),
    the DFU (fs_dfu_max) and the reach (every outlet within FS_REACH of its sink), outlets side by side."""
    offs = outlet_offsets(eq, w)
    d = eq_dfu(eq)
    n = max(1, int(math.ceil(len(offs) / float(FS_LINES))),
            int(math.ceil(d * len(offs) / float(fs_dfu_max()) - 1e-9)))
    while n < len(offs):
        gs = _split(offs, n)
        if all(abs(o - sum(g) / len(g)) <= FS_REACH + 1e-6 for g in gs for o in g):
            return gs
        n += 1
    return _split(offs, n)


def _split(offs, n):
    k, r = divmod(len(offs), n)
    out, i = [], 0
    for j in range(n):
        m = k + (1 if j < r else 0)
        out.append(offs[i:i + m])
        i += m
    return [g for g in out if g]


def outlet_points(it, W, D):
    """Plan points of the item's drain outlets (under its bowls, over the front half)."""
    du, dv = S.wall_dir(it.wall)
    y = float(getattr(it, "y0", 0.0)) + it.d / 2.0
    c = S.wall_point(it.wall, it.along, y, W, D)
    return [(c[0] + du * o, c[1] + dv * o) for o in outlet_offsets(it.eq, it.w)]


def outlet_loads(insts, W, D):
    """{id(floor sink): [(key, outlets, dfu)]}: every indirect outlet to the nearest floor sink that serves its
    fixture, as the drain lines run."""
    sinks = [i for i in insts if i.key == "floor_sink"]
    out = dict((id(f), []) for f in sinks)
    for it in [i for i in insts if i.eq.indirect]:
        mine = [f for f in sinks if it.key in f.serves] or []
        if not mine:
            continue
        per = {}
        for p in outlet_points(it, W, D):
            f = min(mine, key=lambda f: math.hypot(f.centre()[0] - p[0], f.centre()[1] - p[1]))
            per[id(f)] = per.get(id(f), 0) + 1
        for f in mine:
            n = per.get(id(f), 0)
            if n:
                out[id(f)].append((it.key, n, n * eq_dfu(it)))
    return out


def receptor_dfu(fs, loads):
    """IPC 709.4: what discharges to the floor sink, not less than its own value; (dfu, rows)."""
    rows = loads.get(id(fs), [])
    got = sum(r[2] for r in rows)
    return max(got, eq_dfu(C.EQUIP["floor_sink"])), rows
