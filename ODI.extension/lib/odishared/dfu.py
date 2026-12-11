# -*- coding: utf-8 -*-
"""Drainage fixture units (DFU): the IPC tables that size drains and vents from them, shared by the ODI tools that
design drainage (ADA Restroom, Commercial Kitchen). Pure Python; sizes are nominal inches. A fixture's own DFU is its
tool's business (catalog default, or the ODI DFU type parameter of a prepared family: odishared.params.DFU).

    horizontal fixture branch   IPC Table 710.1(2)
    building drain / sewer      IPC Table 710.1(1) at 1/4" per ft
    combination waste and vent  IPC Table 915.2.2 (IPC 2018/2021: 912.3)
    vent, by half the drain     IPC 906.2 (and 915.2.4 for a CWV's dry vent): one-half the drain, 1-1/4" min
    vent, by stack and length   IPC Table 906.1
"""

NOMINAL = (1.25, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0, 8.0)

# IPC Table 710.1(2): horizontal fixture branch, max DFU by size
BRANCH_DFU = ((1.25, 1), (1.5, 3), (2.0, 6), (2.5, 12), (3.0, 20), (4.0, 160), (5.0, 360), (6.0, 620), (8.0, 1400))
# IPC Table 710.1(1): building drain / sewer at 1/4" per ft, max DFU by size
DRAIN_DFU = ((2.0, 24), (2.5, 31), (3.0, 42), (4.0, 216), (5.0, 480), (6.0, 840), (8.0, 1920))
# IPC Table 915.2.2: combination waste and vent pipe, (size, DFU to a horizontal branch, DFU to the building drain)
CWV_DFU = ((2.5, 6, 26), (3.0, 12, 31), (4.0, 20, 50), (5.0, 160, 250), (6.0, 360, 575))
# IPC Table 906.1: (soil / waste stack size, max DFU, {vent size: max developed length ft})
VENT_TABLE = (
    (1.5, 8, {1.25: 50, 1.5: 150}),
    (1.5, 10, {1.25: 30, 1.5: 100}),
    (2.0, 12, {1.25: 30, 1.5: 75, 2.0: 200}),
    (2.0, 20, {1.25: 26, 1.5: 50, 2.0: 150}),
    (2.5, 42, {1.5: 30, 2.0: 100, 2.5: 300}),
    (3.0, 10, {1.5: 42, 2.0: 150, 2.5: 360, 3.0: 1040}),
    (3.0, 21, {1.5: 32, 2.0: 110, 2.5: 270, 3.0: 810}),
    (3.0, 53, {1.5: 27, 2.0: 94, 2.5: 230, 3.0: 680}),
    (3.0, 102, {1.5: 25, 2.0: 86, 2.5: 210, 3.0: 620}),
    (4.0, 43, {2.0: 35, 2.5: 85, 3.0: 250, 4.0: 980}),
    (4.0, 140, {2.0: 27, 2.5: 65, 3.0: 200, 4.0: 750}),
    (4.0, 320, {2.0: 23, 2.5: 55, 3.0: 170, 4.0: 640}),
    (4.0, 540, {2.0: 21, 2.5: 50, 3.0: 150, 4.0: 580}),
)


def size_for(table, dfu, col=1, min_size=0.0):
    """Smallest size in `table`, not below min_size, that carries `dfu` (the largest when none does)."""
    for row in table:
        if row[0] >= min_size - 1e-9 and dfu <= row[col] + 1e-9:
            return row[0]
    return table[-1][0]


def capacity(table, size, col=1):
    """DFU a size carries in `table` (0 below the table's smallest)."""
    got = 0
    for row in table:
        if row[0] <= size + 1e-9:
            got = row[col]
    return got


def half_size(drain):
    """IPC 906.2: a vent not less than one-half the drain it serves, 1-1/4" min."""
    half = max(drain / 2.0, 1.25)
    return next((n for n in NOMINAL if n >= half - 1e-9), NOMINAL[-1])


def vent_size(drain_req, length_ft=0.0):
    """IPC 906.2: half the required drain diameter, 1-1/4" min; one size up past 40 ft developed length."""
    v = half_size(drain_req)
    if length_ft > 40.0:
        v = next((n for n in NOMINAL if n > v + 1e-9), v)
    return v


def vent_size_906(drain, dfu, length_ft):
    """Smallest vent (IPC Table 906.1) for a stack `drain` with `dfu` and developed length; None past the table."""
    rows = sorted((r for r in VENT_TABLE if r[0] >= drain - 1e-9 and dfu <= r[1]), key=lambda r: (r[0], r[1]))
    if not rows:
        return None
    lens = rows[0][2]
    for v in sorted(lens):
        if v >= half_size(drain) - 1e-9 and lens[v] >= length_ft - 1e-9:
            return v
    return None


def dfu_of(text, default):
    """The DFU an ODI DFU text gives ("2", "2 DFU"), else default."""
    try:
        v = float(u"{0}".format(text).replace(u"DFU", u"").strip())
        return v if v >= 0.0 else default
    except Exception:
        return default
