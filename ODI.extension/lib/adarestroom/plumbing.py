# -*- coding: utf-8 -*-
"""Plumbing calculations for a restroom: DFU, drain/vent sizing, WSFU demand,
supply pipe sizing and pressure check. Pure Python; inches / psi / gpm.

References (IPC 2021):
    709.1        drainage fixture units and trap sizes
    710.1(2)     horizontal fixture branch capacity
    906.2        individual vent >= 1/2 drain diameter, 1-1/4" min
    604.3        minimum flow pressure at fixture (typ.)
    604.5        minimum fixture branch supply size
    604.8        pressure > 80 psi requires a pressure-reducing valve
    E103.3(2/3)  WSFU and demand (Hunter's curve)
    416.5        public lavatory water <= 110 F (ASSE 1070 / 1069 / 1071)
"""

import math

from adarestroom.catalog import fmt_pipe
from odishared.dfu import BRANCH_DFU, half_size, size_for  # noqa: F401  (IPC 710.1(2), 906.2)

# IPC Table E103.3(3): demand gpm vs WSFU
DEMAND_TANK = [(0, 0.0), (1, 3.0), (2, 5.0), (3, 6.5), (4, 8.0), (5, 9.4), (6, 10.7), (7, 11.8), (8, 12.8),
               (9, 13.7), (10, 14.6), (12, 16.0), (14, 17.0), (16, 18.0), (18, 18.8), (20, 19.6),
               (25, 21.5), (30, 23.3), (35, 24.9), (40, 26.3), (50, 29.1), (60, 32.0)]
DEMAND_VALVE = [(0, 0.0), (1, 15.0), (5, 15.0), (6, 17.4), (7, 19.8), (8, 22.2), (9, 24.6), (10, 27.0),
                (12, 28.6), (14, 30.2), (16, 31.8), (18, 33.4), (20, 35.0), (25, 38.0), (30, 42.0),
                (35, 44.0), (40, 46.0), (50, 50.0), (60, 54.0)]

# Copper tube type L inside diameters (nominal -> ID inches)
COPPER_L_ID = [(0.5, 0.545), (0.75, 0.785), (1.0, 1.025), (1.25, 1.265), (1.5, 1.505), (2.0, 1.985),
               (2.5, 2.465), (3.0, 2.945)]

# Uponor AquaPEX red / blue straight-length submittals: nominal, inside and outside diameter, inches.
AQUAPEX = [(0.5, 0.475, 0.625), (0.75, 0.671, 0.875), (1.0, 0.862, 1.125)]

MAX_VEL_COLD = 8.0   # fps (IPC E202 typ.)
MAX_VEL_HOT = 5.0    # fps (erosion limit for copper, typ.)
PSI_PER_FT = 0.433
MAX_STATIC_PSI = 80.0


def _interp(table, x):
    if x <= table[0][0]:
        return table[0][1]
    for (x0, y0), (x1, y1) in zip(table, table[1:]):
        if x <= x1:
            return y0 + (y1 - y0) * (x - x0) / float(x1 - x0)
    return table[-1][1]


def demand_gpm(wsfu, flush_valve):
    return _interp(DEMAND_VALVE if flush_valve else DEMAND_TANK, wsfu)


def pipe_for_flow(gpm, max_fps, min_size=0.5):
    """Smallest type L copper size carrying gpm at <= max_fps."""
    for nom, d in COPPER_L_ID:
        if nom < min_size:
            continue
        cap = 2.448 * d * d * max_fps
        if gpm <= cap + 1e-9:
            return nom
    return COPPER_L_ID[-1][0]


def velocity(gpm, nom):
    for n, d in COPPER_L_ID:
        if abs(n - nom) < 1e-6:
            return gpm / (2.448 * d * d)
    return 0.0


def aquapex_velocity(gpm, nom):
    for n, inside, _outside in AQUAPEX:
        if abs(n - nom) < 1e-6:
            return gpm / (2.448 * inside * inside)
    raise ValueError("Unsupported AquaPEX red/blue size: {0:g} inches.".format(nom))


def aquapex_for_flow(gpm, max_fps, min_size=0.5):
    """Smallest documented red/blue AquaPEX size within the selected velocity limit, or None."""
    for nom, inside, _outside in AQUAPEX:
        if nom >= min_size and gpm <= 2.448 * inside * inside * max_fps + 1e-9:
            return nom
    return None


def branch_size(total_dfu, min_size):
    return size_for(BRANCH_DFU, total_dfu, min_size=min_size)


def vent_size(drain):
    """IPC 906.2: individual vent at least half the drain diameter, 1-1/4" min."""
    return half_size(drain)


class FixtureLoad(object):
    def __init__(self, tag, spec, qty=1):
        self.tag = tag
        self.spec = spec
        self.qty = qty


def calculate(loads, static_psi=60.0, elev_ft=4.0, loss_psi=8.0):
    """Return a dict with per-fixture rows, totals, sizes, pressure status and notes."""
    rows = []
    dfu = 0
    wsfu_c = wsfu_h = wsfu = 0.0
    any_valve = False
    need_psi = 0.0
    has_wc = False
    max_drain = 0.0
    for ld in loads:
        s = ld.spec
        q = ld.qty
        dfu += s.dfu * q
        wsfu_c += s.wsfu_c * q
        wsfu_h += s.wsfu_h * q
        wsfu += s.wsfu * q
        any_valve = any_valve or s.flush_valve
        need_psi = max(need_psi, s.psi)
        max_drain = max(max_drain, s.drain)
        if s.Key.startswith("wc"):
            has_wc = True
        rows.append({
            "tag": ld.tag,
            "label": s.Label,
            "qty": q,
            "dfu": s.dfu,
            "trap": s.trap,
            "drain": s.drain,
            "vent": max(s.vent, vent_size(s.drain)),
            "cw": s.cw,
            "hw": s.hw,
            "wsfu": s.wsfu,
            "psi": s.psi,
        })

    san = branch_size(dfu, 3.0 if has_wc else max_drain)
    vent_branch = 2.0 if has_wc else vent_size(san)
    gpm_total = demand_gpm(wsfu, any_valve)
    gpm_hot = demand_gpm(wsfu_h, False)
    min_cw = 1.0 if any(r["cw"] and r["cw"] >= 1.0 for r in rows) else 0.75
    cw_main = pipe_for_flow(gpm_total, MAX_VEL_COLD, min_size=min_cw)
    hw_main = pipe_for_flow(gpm_hot, MAX_VEL_HOT, min_size=0.5) if wsfu_h > 0 else None
    pex_cw = aquapex_for_flow(gpm_total, MAX_VEL_COLD, min_cw) if wsfu <= DEMAND_VALVE[-1][0] else None
    pex_hw = aquapex_for_flow(gpm_hot, MAX_VEL_HOT) if 0 < wsfu_h <= DEMAND_TANK[-1][0] else None

    residual = static_psi - PSI_PER_FT * elev_ft - loss_psi
    pressure_ok = residual >= need_psi
    notes = ["Supply sizes and velocities use copper Type L inside diameters; they are not sized for Uponor PEX."]
    if wsfu > DEMAND_VALVE[-1][0] or wsfu_h > DEMAND_TANK[-1][0]:
        notes.append("Demand exceeds the implemented WSFU table and is capped: size the supply separately.")
    if static_psi > MAX_STATIC_PSI:
        notes.append("Static pressure {0:.0f} psi > 80 psi: provide pressure-reducing valve (IPC 604.8).".format(static_psi))
    if not pressure_ok:
        notes.append("Residual {0:.1f} psi below {1:.0f} psi required at the most demanding fixture: "
                     "verify street pressure or add booster (IPC 604.3).".format(residual, need_psi))
    if wsfu_h > 0:
        notes.append("Lavatory hot water limited to 110 F max via ASSE 1070 thermostatic mixing valve (IPC 416.5).")
        notes.append("Insulate / guard exposed drain and supply pipes under the lavatory (ADA 606.5).")
    if any_valve:
        notes.append("Flush valves: 1\" min supply to WC valve, 3/4\" to urinal valve (IPC 604.5); "
                     "wall-hung fixtures need a carrier in a 6\" min wet-wall chase.")
    notes.append("Water hammer arrestors at quick-closing valves (IPC 604.9).")
    notes.append("Every trap vented (IPC 901-917); vent terminates or ties in 6\" above the flood rim of the highest fixture (IPC 905.4).")

    return {
        "rows": rows,
        "dfu": dfu,
        "wsfu_c": wsfu_c,
        "wsfu_h": wsfu_h,
        "wsfu": wsfu,
        "flush_valve": any_valve,
        "gpm": gpm_total,
        "gpm_hot": gpm_hot,
        "sanitary_branch": san,
        "vent_branch": vent_branch,
        "cw_main": cw_main,
        "cw_vel": velocity(gpm_total, cw_main),
        "hw_main": hw_main,
        "hw_vel": velocity(gpm_hot, hw_main) if hw_main else 0.0,
        "pex_cw": pex_cw,
        "pex_hw": pex_hw,
        "need_psi": need_psi,
        "static_psi": static_psi,
        "residual_psi": residual,
        "pressure_ok": pressure_ok,
        "notes": notes,
    }


def summary_lines(calc):
    out = []
    for r in calc["rows"]:
        out.append(u"{tag}: {dfu} DFU, trap {trap}, drain {drain}, vent {vent}, CW {cw}, HW {hw}, {wsfu} WSFU, {psi:.0f} psi min".format(
            tag=r["tag"], dfu=r["dfu"], trap=fmt_pipe(r["trap"]), drain=fmt_pipe(r["drain"]), vent=fmt_pipe(r["vent"]),
            cw=fmt_pipe(r["cw"]), hw=fmt_pipe(r["hw"]), wsfu=r["wsfu"], psi=r["psi"]))
    out.append(u"Total: {0} DFU -> sanitary branch {1} (IPC 710.1(2)); branch vent {2}".format(
        calc["dfu"], fmt_pipe(calc["sanitary_branch"]), fmt_pipe(calc["vent_branch"])))
    hw = u", HW {0} at {1:.1f} gpm ({2:.1f} fps)".format(
        fmt_pipe(calc["hw_main"]), calc["gpm_hot"], calc["hw_vel"]) if calc["hw_main"] else ""
    out.append(u"Supply (copper reference, not PEX): {0:.1f} WSFU -> {1:.1f} gpm, CW {2} ({3:.1f} fps){4}".format(
        calc["wsfu"], calc["gpm"], fmt_pipe(calc["cw_main"]), calc["cw_vel"], hw))
    cold = fmt_pipe(calc["pex_cw"]) if calc["pex_cw"] else u"not available within documented red/blue sizes"
    hot = (fmt_pipe(calc["pex_hw"]) if calc["pex_hw"] else u"not available within documented red/blue sizes") \
        if calc["wsfu_h"] else u"not required"
    out.append(u"Preliminary AquaPEX (velocity only): blue CW {0}; red HW {1}. Verify pressure losses and fittings."
               .format(cold, hot))
    out.append(u"Pressure: {0:.0f} psi static -> {1:.1f} psi residual vs {2:.0f} psi required: {3}".format(
        calc["static_psi"], calc["residual_psi"], calc["need_psi"], "OK" if calc["pressure_ok"] else "LOW"))
    return out


def exhaust_cfm(wc_count, urinal_count):
    """IMC Table 403.3.1.1: public toilet rooms 70 cfm per WC/urinal (intermittent), 50 continuous."""
    n = max(1, wc_count + urinal_count)
    return 70 * n, 50 * n


def light_count(area_sf, sf_per_fixture=50.0):
    return max(1, int(math.ceil(area_sf / sf_per_fixture - 1e-9)))
