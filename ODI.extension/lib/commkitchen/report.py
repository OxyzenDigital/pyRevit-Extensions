# -*- coding: utf-8 -*-
"""The calculations and the schedule of a kitchen as text (both tabs of the window). Pure Python."""

from commkitchen import catalog as C
from commkitchen import rules as R


def calc_text(cfg, sc):
    c = R.calcs(cfg, sc)
    lines = []
    h = c["hood"]
    if h:
        lines += [u"EXHAUST (IMC 507.13)",
                  u"  {0:,.0f} cfm - {1} duty, {2:.0f} cfm/ft x {3}".format(h["exhaust_cfm"], h["duty"], h["cfm_per_ft"],
                                                                         C.fmt_ft_in(sc.hood.w)),
                  u"  Exhaust units: 2,500-3,000 cfm each (typical practice), more than 3,000 cfm splits the hood",
                  u"  {0} unit(s) of {1:,.0f} cfm{2}".format(
                      h["units"], h["unit_cfm"], u", collars {0} apart".format(C.fmt_ft_in(h["spacing"]))
                      if h["units"] > 1 else u""),
                  u"  Grease duct{3} {0:.0f}\" round or {1:.0f}\"x{1:.0f}\": {2:,.0f} fpm".format(
                      h["duct_round"], h["duct_square"], h["v_round"], u" per unit" if h["units"] > 1 else u""),
                  u"    smallest round at 2,000 fpm or less (1,500-2,500 design; 500 min, IMC 506.3.4)",
                  u"  {0} 40\" above roof, 10 ft from intakes / lot lines".format(
                      u"{0} upblast fans".format(h["units"]) if h["units"] > 1 else u"Upblast fan"),
                  u"MAKEUP AIR (IMC 508)",
                  u"  {0:,.0f} cfm dedicated ({1:.0f}%), {2:,.0f} cfm transferred".format(
                      h["mua_cfm"], cfg.mua_fraction * 100.0, h["transfer_cfm"]),
                  u"  {0}".format(u"{0} diffuser(s) at ~{1:.0f} cfm".format(h["diffusers"], C.MUA_DIFFUSER_CFM)
                                  if cfg.mua_mode == "ceiling" else u"through the hood's front plenum"),
                  u""]
    w = c["hw"]
    if w["peak_gpm"]:
        lines += [u"HOT WATER",
                  u"  Peak {0:.1f} gpm at {1:.0f} F setpoint".format(w["peak_gpm"], cfg.setpoint_f),
                  u"  {0:,.0f} Btu/h tankless = {1:.1f} gpm at {2:.0f} F rise -> {3} unit(s)".format(
                      cfg.tankless_btu, w["unit_gpm"], w["dt"], w["units"]),
                  u"  ASSE 1070 mixing valve to hand sinks (100-110 F)", u""]
    z = R.supp_calc(sc)
    if z and cfg.suppression:
        lines += [u"HOOD SUPPRESSION (UL 300 wet chemical)",
                  u"  {0}: {1} flow points over the plenum, duct and appliances".format(z["text"], z["flow"]),
                  u"  Trips the gas valve, the power under the hood and the fire alarm", u""]
    g = c["gi"]
    if g["rows"]:
        lines.append(u"GREASE INTERCEPTOR - precast concrete, buried outside (IPC 1003.3)")
        for what, v, note in g["rows"]:
            lines.append(u"  {0}: {1:g} DFU  ({2})".format(what, v, note))
        lines += [u"  Total {0:g} DFU (IPC 709) -> {1:,} gal by UPC Table 1014.3.6; {2:,} gal minimum".format(
                      g["dfu"], g["table_gal"], g["min_gal"]),
                  u"  Size: {0:,} gal{1}".format(g["gal"], u" (set)" if getattr(cfg, "gi_gal", None) else u""), u""]
    s_ = c.get("san")
    if s_ and s_["rows"]:
        lines += [u"SANITARY (not through the interceptor)",
                  u"  {0}: {1:g} DFU".format(u", ".join(r[0] for r in s_["rows"]), s_["dfu"]), u""]
    f = c.get("fan")
    if h and f:
        lines += [u"EXHAUST FAN (roof, upblast) - as modeled",
                  u"  {0:,.0f} cfm at {1:.2f}\" w.c. external static".format(f["cfm"], f["sp"]),
                  u"  {0:.0f}\" hood collar / welded grease duct, {1:.0f}\" long: {2:,.0f} fpm (500 min, 2,500 max)".format(
                      f["duct"], f["len_in"], f["fpm"]), u""]
    cl = c.get("cool")
    if cl and sc.of("rtu"):
        lines += [u"COOLING (rooftop unit, own duct network)",
                  u"  {0:,.0f} Btu/h -> {1:g} ton, {2:,.0f} cfm; {3} supply / {4} return".format(
                      cl["total"], cl["unit_tons"], cl["cfm"], cl["supplies"], cl["returns"]), u""]
    lt = c.get("light")
    if lt:
        lines += [u"LIGHTING", u"  {0} x 2x4 LED troffer, {1:.0f} fc (FDA 50 fc)".format(lt["n"], lt["fc"]), u""]
    try:
        from commkitchen import mep as M
        mp = M.get(sc) if R._planned(sc) else None
    except Exception:
        mp = None
    if mp is not None:
        gd, wd = mp.data.get("gas"), mp.data.get("water")
        if gd:
            lines += [u"GAS PIPING (IFGC Table 402.4(2))",
                      u"  {0:,.0f} cfh, {1:.0f} ft: main {2:g}\", cook {3:g}\", heater {4:g}\"".format(
                          gd["cfh"], gd["longest_ft"], gd["main"], gd["cook"], gd["heater"]), u""]
        if wd:
            lines += [u"WATER PIPING (IPC Appendix E)",
                      u"  Cold {0:g} WSFU / {1:.1f} gpm: {2:g}\"; hot {3:g} WSFU / {4:.1f} gpm: {5:g}\"".format(
                          wd["cw_wsfu"], wd["cw_gpm"], wd["cw_main"], wd["hw_wsfu"], wd["hw_gpm"], wd["hw_main"]), u""]
    cs = getattr(sc, "circuits", None)
    if cs:
        from commkitchen import elec as E
        pl = E.panel_load(cfg, cs)
        lines += [u"PANEL ({0})".format(cfg.service),
                  u"  {0} circuits, {1} spaces: {2:.1f} kVA connected, {3:.1f} kVA demand (NEC 220.56, {4:.0f}%)".format(
                      len(cs), pl["spaces"], pl["connected"] / 1000.0, pl["demand"] / 1000.0, pl["factor"] * 100.0),
                  u"  {0:.0f} A at {1} V {2}-phase: {3} A main".format(pl["amps"], pl["volts"], 3 if pl["poles"] == 3 else 1,
                                                                      pl["main"]), u""]
    ld = c["load"]
    lines += [u"UTILITIES",
              u"  Gas {0:,.0f} Btu/h connected".format(float(ld["gas_btu"])),
              u"  Electric {0:.1f} kW connected".format(float(ld["kw"])), u""]
    counts = {}
    for i in sc.insts:
        if i.key in ("baffle",):
            continue
        counts[i.eq.Label] = counts.get(i.eq.Label, 0) + 1
    lines.append(u"SCHEDULE")
    for k in sorted(counts):
        lines.append(u"  {0} x {1}".format(counts[k], k))
    return u"\n".join(lines)
