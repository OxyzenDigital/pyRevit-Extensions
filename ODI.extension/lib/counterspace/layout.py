# -*- coding: utf-8 -*-
"""Counter space layout engine: one straight sales counter, the cashiers' aisle and the back bar behind it.

Frame (inches): x along the counter from its left end as a customer facing it sees it, y out from the face of the
wall behind toward the customer, z above the floor. So the bands, from y = 0:

    0 .. back_d                 the back bar: base cabinets and a top, shelving above
    back_d .. + aisle           the cashiers' aisle
    .. + counter_d              the front counter
    .. + queue                  the customers' floor

Order (each step sees what came before):
  1. the front counter in pieces, from the closed end to the staff gate: the hot food case and its pickup, then each
     register with the counter a customer sets goods on beside it (the first one is the accessible one: 36" long,
     36" high at most), the lottery after the first register, impulse displays between the others, the gate
  2. the length: what those pieces take, or what the back bar needs if that is more, in whole feet; what is left
     over goes to the displays
  3. the tops (the accessible pieces lower when the counter is higher than 36") and the bases under them: glass
     showcases to the customers, closed cabinets under the registers and the food
  4. the back bar from the closed end: the drive-through bay, the hand sink, the tobacco sections, novelty shelving
     in what is left; base cabinets below, a drop safe in the one nearest the first register
  5. what stands on the tops, a receptacle for everything with a plug, the gate, the closed end
  6. the clear floor: the aisle, the queue, the clear floor space at each accessible piece

Pure Python (CPython-testable). Inches.
"""

import math

from counterspace import catalog as C


class Config(object):
    def __init__(self, **kw):
        self.store_sf = 2500.0             # sales area
        self.auto = True                   # counts and clearances from the store's format (sized())
        self.n_reg, self.lottery_bins, self.n_tobacco = 2, 24, 3
        self.food, self.drive = "none", "none"
        self.gate, self.gate_end, self.gate_w = True, "right", C.GATE_W
        self.closed_end = "wall"
        self.counter_h, self.counter_d = 36.0, 30.0
        self.top_t, self.overhang = 1.5, 1.0
        self.top_mat = "solid"
        self.under_set = "open"            # below the set-down counters: grab-and-go goods the customer reaches
        self.under_lotto = "showcase"      # below the lottery: goods under glass, taken out by the cashier
        self.under_disp = "showcase"       # below the display spaces
        self.ledge = True                  # a 42 in ledge on the customers' side at each register
        self.aisle = 42.0
        self.back_d, self.back_base_h, self.upper_d, self.back_h = 24.0, 36.0, 16.0, 84.0
        self.safe = True
        self.back_shelf = "slat"           # above the back bar beside the tobacco: slatwall shelves | shelving units
        self.shelf_light = True            # an LED valance over each section of shelving
        self.ceiling = True                # a ceiling over the counter and the customers' floor
        self.clg_h = 108.0                 # its height
        self.lighting = "pendant"          # over the counter: pendant | panel | none (the customers' floor: panels)
        self.glazing = False               # security glazing along the counter's front
        self.cameras = True                # dome cameras on the ceiling
        self.queue = 60.0
        self.length = None                 # the run there is; None: as long as it takes
        self.backing, self.ceiling_h = "wall", 120.0
        self.dt_sill = 36.0
        self.shape = "straight"            # straight | L | Linv | island
        self.wing2 = 0.0                   # the second wing of an L, along its wall; 0: as long as it needs
        self.offset = 0.0                  # the opening between the corner and the second wing's counter; 0: joined
        self.wing = "main"                 # which wing this config plans: main | side (set by plan_all)
        self.order = None                  # the front counter's blocks arranged by hand (arrange.py); None: automatic
        self.removed = []                  # display spaces taken out by hand
        for k, v in kw.items():
            if not hasattr(self, k):
                raise AttributeError(k)
            setattr(self, k, v)

    def copy(self, **kw):
        c = Config(**dict(self.__dict__))
        c.order = list(self.order) if self.order else None
        c.removed = list(self.removed or [])
        for k, v in kw.items():
            setattr(c, k, v)
        return c

    @property
    def ya(self):
        return self.back_d

    @property
    def yc(self):
        """The cashiers' edge of the front counter."""
        return self.back_d + self.aisle

    @property
    def yf(self):
        """The customers' edge of the front counter."""
        return self.yc + self.counter_d

    @property
    def is_l(self):
        return self.shape in C.L_SHAPES

    @property
    def food_here(self):
        """The food counter: on the second wing of an L, else on this run."""
        return "none" if (self.is_l and self.wing == "main") else self.food

    @property
    def drive_here(self):
        if self.shape == "island" or self.wing == "side" or (self.is_l and self.drive == "end"):
            return "none"
        return self.drive

    @property
    def end_kind(self):
        """What closes the aisle's end away from the gate: wall | panel | corner (an L's main wing) | window."""
        if self.is_l and self.wing == "main":
            return "corner"
        if self.drive_here == "end":
            return "window"
        if self.shape == "island" or self.wing == "side":
            return "panel"
        return self.closed_end

    @property
    def gate_side(self):
        """The end the gate is at, as drawn: an L keeps it away from the corner."""
        return {"L": "right", "Linv": "left"}.get(self.shape, self.gate_end)

    @property
    def low_h(self):
        """The height of the accessible pieces."""
        return min(self.counter_h, C.ADA_COUNTER_H)


def sized(cfg):
    """A copy with the counts and clearances the store's format suggests."""
    f = C.format_for(cfg.store_sf)
    return cfg.copy(n_reg=f.registers, lottery_bins=f.bins, n_tobacco=f.tobacco, queue=f.queue, aisle=f.aisle)


class Seg(object):
    """A piece of the front counter. ada: the accessible portion of its kind."""

    def __init__(self, kind, w, h, ada=False, n=0):
        self.kind, self.x0, self.w, self.h, self.ada, self.n = kind, 0.0, float(w), float(h), ada, n
        self.blk = None                    # the block it moves with when the counter is arranged by hand

    @property
    def x1(self):
        return self.x0 + self.w

    @property
    def x(self):
        return self.x0 + self.w / 2.0

    @property
    def name(self):
        return C.SEG_NAMES[self.kind] + (u" {0}".format(self.n) if self.n else u"")

    def __repr__(self):
        return "<{0} {1:g} at {2:g}>".format(self.kind, self.w, self.x0)


class Bay(Seg):
    """A piece of the back bar."""

    @property
    def name(self):
        return C.BAY_NAMES[self.kind]


class Base(object):
    """A cabinet. row: front | back. y0: its back (the cashiers' side of the front counter, the wall for the back
    bar); it faces +y either way."""

    def __init__(self, kind, row, x0, w, y0, d, h):
        self.kind, self.row = kind, row
        self.x0, self.w, self.y0, self.d, self.h = float(x0), float(w), float(y0), float(d), float(h)

    @property
    def x1(self):
        return self.x0 + self.w

    @property
    def x(self):
        return self.x0 + self.w / 2.0

    def __repr__(self):
        return "<{0} {1:g} at {2:g}>".format(self.kind, self.w, self.x0)


class Top(object):
    def __init__(self, row, x0, x1, y0, d, h):
        self.row, self.x0, self.x1, self.y0, self.d, self.h = row, float(x0), float(x1), float(y0), float(d), float(h)


class Part(object):
    """Anything else placed: a box, and the way its front faces (+y the customers, -y the cashiers, +x / -x)."""

    def __init__(self, key, x0, x1, y0, y1, z0, z1, face="+y", of=None, label=None, n=0):
        self.key, self.item = key, C.ITEMS.get(key)
        self.x0, self.x1, self.y0, self.y1, self.z0, self.z1 = [float(v) for v in (x0, x1, y0, y1, z0, z1)]
        self.face, self.of, self.n = face, of, n
        self.label = label or (self.item.short if self.item else key)

    @property
    def x(self):
        return (self.x0 + self.x1) / 2.0

    @property
    def y(self):
        return (self.y0 + self.y1) / 2.0

    @property
    def w(self):
        """Across its front."""
        return (self.x1 - self.x0) if self.face in ("+y", "-y") else (self.y1 - self.y0)

    @property
    def d(self):
        return (self.y1 - self.y0) if self.face in ("+y", "-y") else (self.x1 - self.x0)

    @property
    def h(self):
        return self.z1 - self.z0

    @property
    def origin(self):
        """(x, y) of the middle of its back."""
        return {"+y": (self.x, self.y0), "-y": (self.x, self.y1), "+x": (self.x0, self.y), "-x": (self.x1, self.y)}[self.face]

    @property
    def name(self):
        return u"{0} {1}".format(self.label, self.n) if self.n else self.label

    @property
    def powered(self):
        return self.item is not None and self.item.powered

    def __repr__(self):
        return "<{0} x={1:g} y={2:g}>".format(self.key, self.x, self.y)


class Zone(object):
    def __init__(self, name, kind, x0, x1, y0, y1, code=u""):
        self.name, self.kind, self.x0, self.x1, self.y0, self.y1, self.code = name, kind, x0, x1, y0, y1, code
        self.of = None


class Space(object):
    def __init__(self, cfg):
        self.cfg = cfg
        self.fmt = C.format_for(cfg.store_sf)
        self.L, self.need = 0.0, 0.0
        self.segs, self.bays, self.bases, self.tops, self.parts, self.zones, self.notes = [], [], [], [], [], [], []

    def of(self, *keys):
        return [p for p in self.parts if p.key in keys]

    def segs_of(self, *kinds):
        return [s for s in self.segs if s.kind in kinds]

    def bays_of(self, *kinds):
        return [b for b in self.bays if b.kind in kinds]

    @property
    def powered(self):
        return [p for p in self.parts if p.powered]

    @property
    def lights(self):
        """The hard-wired lights: no receptacle; on lighting circuits."""
        return [p for p in self.parts if p.key in C.LIGHT_KEYS]

    @property
    def overhead(self):
        return [p for p in self.parts if p.z0 >= C.OVERHEAD - 0.01]

    @property
    def ceiling_box(self):
        """(x0, x1, y0, y1) of the ceiling: the counter space and the customers' floor (and the route behind an
        island). The second wing of an L stops where the main wing's ceiling is; None when nothing is left."""
        cfg = self.cfg
        y0 = -C.ROUTE_BEHIND if cfg.shape == "island" else 0.0
        x0, x1 = 0.0, self.L
        if cfg.wing == "side":
            cut = cfg.yf + cfg.queue - cfg.back_d
            if cfg.gate_side == "left":
                x0 = cut
            else:
                x1 = self.L - cut
            if x1 - x0 < 12.0:
                return None
        return (x0, x1, y0, cfg.yf + cfg.queue)

    @property
    def counter_len(self):
        """The front counter without the gate."""
        return sum(s.w for s in self.segs if s.kind not in C.NO_TOP)

    @property
    def staff_sf(self):
        return self.L * self.cfg.yc / 144.0

    @property
    def footprint_sf(self):
        return self.L * (self.cfg.yf + self.cfg.queue) / 144.0


def _up(v, m):
    return math.ceil(v / m - 1e-9) * m


def greedy(n, widths):
    """Widths from the list, the widest first, that make up n inches."""
    out, n = [], round(n, 3)
    for w in widths:
        while n >= w - 1e-6:
            out.append(w)
            n -= w
    if n > 0.01:
        out.append(n)
    return out


# ---------------------------------------------------------------------------------------------------------------------
# 1-2. The front counter and the length
# ---------------------------------------------------------------------------------------------------------------------
def front_blocks(cfg):
    """[(block, [Seg])] from the closed end toward the gate, in the automatic order. A block is what moves as one
    when the counter is arranged by hand: the food case with its pickup counter, a register with its landing, the
    lottery, a display space."""
    h, low = cfg.counter_h, cfg.low_h
    n_reg = max(1, int(cfg.n_reg))
    out = []
    if cfg.food_here != "none":
        segs = [Seg("food", C.FOOD_W, h)]
        if cfg.food_here == "service":
            segs.append(Seg("pickup", C.ADA_COUNTER_LEN, low, ada=True))
        out.append(("food", segs))
    if cfg.wing == "side":                 # the second wing: the food counter, displays
        out.append(("side", [Seg("display", C.SIDE_DISPLAY_W, h)]))
        n_reg = 0
    for r in range(n_reg):
        num = r + 1 if n_reg > 1 else 0
        out.append(("reg{0}".format(r + 1), [
            Seg("pos", C.POS_W, h, n=num),
            Seg("landing", C.ADA_COUNTER_LEN if r == 0 else C.LAND_W, low if r == 0 else h, ada=r == 0, n=num)]))
        if r == 0 and cfg.lottery_bins > 0:
            out.append(("lottery", [Seg("lottery", C.lottery_w(cfg.lottery_bins), h)]))
        elif n_reg > 1 and "disp{0}".format(r + 1) not in (cfg.removed or ()):
            out.append(("disp{0}".format(r + 1), [Seg("display", C.DISPLAY_W, h)]))
    for blk, segs in out:
        for s in segs:
            s.blk = blk
    return out


def block_order(cfg):
    """The blocks' names in the order they stand: cfg.order where it was arranged by hand, what it does not name
    after it in the automatic order."""
    auto = [b for b, _s in front_blocks(cfg)]
    got = [b for b in (cfg.order or ()) if b in auto]
    return got + [b for b in auto if b not in got]


def front_sequence(cfg):
    """[Seg] from the closed end to the gate, not yet placed."""
    blocks = dict(front_blocks(cfg))
    seq = [s for b in block_order(cfg) for s in blocks[b]]
    if cfg.is_l and cfg.wing == "main":    # at the corner: the way through to the second wing's aisle, a corner top
        seq = [Seg("open", cfg.yc, 0.0), Seg("corner", cfg.counter_d, cfg.counter_h)] + seq
    if cfg.wing == "side":                 # toward the corner: the offset, then the main wing's corner and aisle
        if cfg.offset > 0.01:
            seq.append(Seg("gap", _up(cfg.offset, 6.0), 0.0))
        seq.append(Seg("open", cfg.yf - cfg.back_d, 0.0))
    elif cfg.gate:
        seq.append(Seg("gate", _up(max(cfg.gate_w, 24.0), 6.0), 0.0))
    return seq


def back_need(cfg):
    return (max(0, int(cfg.n_tobacco)) * C.TOBACCO_W + (C.DT_BAY_W if cfg.drive_here == "back" else 0.0) +
            (C.SINK_BAY_W if cfg.food_here == "service" else 0.0))


def needed_length(cfg):
    """(what the front counter's pieces take, what the back bar takes, the run in whole feet)."""
    front = sum(s.w for s in front_sequence(cfg))
    back = back_need(cfg)
    return front, back, _up(max(front, back, 48.0), 12.0)


def _place_front(sp):
    cfg = sp.cfg
    seq = front_sequence(cfg)
    front, _back, L = needed_length(cfg)
    sp.need = L
    if cfg.length and cfg.length > L:
        L = math.floor(cfg.length / 6.0 + 1e-9) * 6.0
    sp.L = L
    extra = L - front
    if cfg.wing == "side":                 # wing2 is measured along its wall from the inside corner
        L = _up(front, 6.0)
        if cfg.wing2 and cfg.wing2 - cfg.back_d > L:
            L = math.floor((cfg.wing2 - cfg.back_d) / 6.0 + 1e-9) * 6.0
        sp.need = L
    sp.L = L
    extra = L - front
    grow = ([s for s in seq if s.kind == "display"][-1:] or [s for s in seq if s.kind == "lottery"] or
            [s for s in seq if s.kind == "landing"])[0]
    grow.w += extra
    x = 0.0
    for s in seq:
        s.x0 = x
        x += s.w
    sp.segs = seq


# ---------------------------------------------------------------------------------------------------------------------
# 3. Tops and bases
# ---------------------------------------------------------------------------------------------------------------------
def _under(cfg, seg):
    if seg.kind in ("pos", "food"):
        return "cabinet"                   # the cash drawer and bags; the case's supplies
    return {"lottery": cfg.under_lotto, "display": cfg.under_disp}.get(seg.kind, cfg.under_set)


def _place_tops_and_bases(sp):
    cfg = sp.cfg
    run = None
    for s in sp.segs:
        if s.kind in C.NO_TOP:
            run = None
            continue
        if run is not None and abs(run.h - s.h) < 0.01 and abs(run.x1 - s.x0) < 0.01:
            run.x1 = s.x1
        else:
            run = Top("front", s.x0, s.x1, cfg.yc, cfg.counter_d, s.h)
            sp.tops.append(run)
    sp.tops.append(Top("back", 0.0, sp.L, 0.0, cfg.back_d, cfg.back_base_h))
    runs = []                              # [kind, h, x0, x1]
    for s in sp.segs:
        if s.kind in C.NO_TOP:
            continue
        k = _under(cfg, s)
        if runs and runs[-1][0] == k and abs(runs[-1][1] - s.h) < 0.01 and abs(runs[-1][3] - s.x0) < 0.01:
            runs[-1][3] = s.x1
        else:
            runs.append([k, s.h, s.x0, s.x1])
    d = cfg.counter_d - cfg.overhang
    for k, h, x0, x1 in runs:
        x = x0
        for w in greedy(x1 - x0, C.CASE_WIDTHS):
            sp.bases.append(Base("filler" if w < 12.0 else k, "front", x, w, cfg.yc, d, h - cfg.top_t))
            x += w


# ---------------------------------------------------------------------------------------------------------------------
# 4. The back bar
# ---------------------------------------------------------------------------------------------------------------------
def _place_back(sp):
    cfg = sp.cfg
    bays = []
    if cfg.drive_here == "back":
        bays.append(Bay("dt", C.DT_BAY_W, 0.0))
    if cfg.food_here == "service":
        bays.append(Bay("sink", C.SINK_BAY_W, 0.0))
    bays += [Bay("tobacco", C.TOBACCO_W, 0.0) for _k in range(max(0, int(cfg.n_tobacco)))]
    rest = sp.L - sum(b.w for b in bays)
    for w in greedy(rest, C.BACK_WIDTHS):
        bays.append(Bay(("slat" if cfg.back_shelf == "slat" else "novelty") if w >= 24.0 else "filler", w, 0.0))
    x = 0.0
    for b in bays:
        b.x0 = x
        x += b.w
    sp.bays = bays
    d, h = cfg.back_d - cfg.overhang, cfg.back_base_h - cfg.top_t
    safe = None
    if cfg.safe:
        pos = sp.segs_of("pos")
        cands = sp.bays_of("tobacco") or sp.bays_of("novelty", "slat")
        if cands and pos:
            safe = min(cands, key=lambda b: abs(b.x - pos[0].x))
    for b in bays:
        kind = {"sink": "back_sink", "filler": "back_filler"}.get(b.kind, "back_safe" if b is safe else "back_base")
        sp.bases.append(Base(kind, "back", b.x0, b.w, 0.0, d, h))
    z0 = cfg.back_base_h + C.BACK_SPLASH
    for b in bays:
        if b.kind in ("tobacco", "novelty", "slat") and cfg.back_h > z0 + 12.0:
            d = C.SLAT_SHELF_D + 0.75 if b.kind == "slat" else cfg.upper_d
            sp.parts.append(Part(b.kind, b.x0, b.x1, 0.0, d, z0, cfg.back_h, label=b.name))
            if cfg.shelf_light:
                it = C.ITEMS["shelf_light"]
                sp.parts.append(Part("shelf_light", b.x0 + 1.0, b.x1 - 1.0, d - it.d, d, cfg.back_h, cfg.back_h + it.h))
    for b in sp.bays_of("sink"):           # the bowl set in the back bar's top, its faucet standing above it
        top = cfg.back_base_h
        sp.parts.append(Part("hand_sink", b.x - 8.0, b.x + 8.0, 2.4, cfg.back_d - cfg.overhang - 3.0,
                             top - C.SINK_BOWL_DROP, top + C.FAUCET_H, label=u"Hand sink"))
    for b in sp.bays_of("dt"):
        ww, wh = C.DT_WINDOW
        sp.parts.append(Part("dt_window", b.x - ww / 2.0, b.x + ww / 2.0, -4.0, 0.0, cfg.dt_sill, cfg.dt_sill + wh,
                             label=u"Drive-through window"))
        it = C.ITEMS["dt_pos"]
        sp.parts.append(Part("dt_pos", b.x0 + 3.0, b.x0 + 3.0 + it.w, 4.0, 4.0 + it.d, cfg.back_base_h,
                             cfg.back_base_h + it.h))


# ---------------------------------------------------------------------------------------------------------------------
# 5. On the counter
# ---------------------------------------------------------------------------------------------------------------------
def _place_parts(sp):
    cfg = sp.cfg
    yc, yf = cfg.yc, cfg.yf
    I = C.ITEMS
    for s in sp.segs:
        if s.kind == "pos":
            it = I["pos"]
            sp.parts.append(Part("pos", s.x - it.w / 2.0, s.x + it.w / 2.0, yc + 2.0, yc + 2.0 + it.d, s.h, s.h + it.h,
                                 "-y", n=s.n))
        elif s.kind == "lottery":
            it = I["lotto_term"]
            sp.parts.append(Part("lotto_term", s.x0 + 1.0, s.x0 + 1.0 + it.w, yc + 2.0, yc + 2.0 + it.d, s.h,
                                 s.h + it.h, "-y"))
            it = I["lotto_bins"]
            bw = C.bins_w(cfg.lottery_bins)
            x = s.x0 + C.TERMINAL_W + (s.w - C.TERMINAL_W - bw) / 2.0
            for w in C.bin_units(cfg.lottery_bins):
                sp.parts.append(Part("lotto_bins", x, x + w, yf - 2.0 - it.d, yf - 2.0, s.h, s.h + it.h,
                                     label=u"Ticket cabinet, {0} dispensers".format(C.UNIT_COLS[w] * C.BIN_TIERS)))
                x += w + C.UNIT_GAP
        elif s.kind == "display":
            it = I["impulse"]
            units = C.fill_units(s.w - 4.0)
            x = s.x + (sum(units) + C.UNIT_GAP * max(len(units) - 1, 0)) / -2.0
            for w in units:
                sp.parts.append(Part("impulse", x, x + w, yf - 2.0 - it.d, yf - 2.0, s.h, s.h + it.h,
                                     label=u"Merchandiser {0:g} in".format(w)))
                x += w + C.UNIT_GAP
        elif s.kind == "food":
            it = I["food_case"]
            y0 = yc + max(0.0, min(3.0, (cfg.counter_d - it.d) / 2.0))     # centred on a counter it nearly fills
            sp.parts.append(Part("food_case", s.x - it.w / 2.0, s.x + it.w / 2.0, y0, y0 + it.d, s.h, s.h + it.h))
        elif s.kind == "gate":
            sp.parts.append(Part("gate", s.x0, s.x1, yf - 3.0, yf - 1.0, 0.0, cfg.counter_h - 2.0, label=u"Staff gate"))
    if cfg.ledge:                          # at each register, stopped at the accessible portions
        for s in sp.segs:
            if s.kind == "pos" and s.h < C.LEDGE_H - 2.0:
                sp.parts.append(Part("ledge", s.x0, s.x1, yf - C.LEDGE_D, yf, s.h, C.LEDGE_H, label=u"Ledge", n=s.n))
    if cfg.drive_here == "end":                 # the wall at the closed end has the window; a shelf under it, a register
        ww, wh = C.DT_WINDOW
        ym = (cfg.ya + yc) / 2.0
        sp.parts.append(Part("dt_window", -4.0, 0.0, ym - ww / 2.0, ym + ww / 2.0, cfg.dt_sill, cfg.dt_sill + wh, "+x",
                             label=u"Drive-through window"))
        sp.parts.append(Part("dt_shelf", 0.0, C.DT_SHELF_D, cfg.ya, yc, cfg.counter_h - cfg.top_t, cfg.counter_h, "+x",
                             label=u"Pass shelf"))
        it = I["dt_pos"]
        sp.parts.append(Part("dt_pos", 2.0, 2.0 + it.d, yc - 2.0 - it.w, yc - 2.0, cfg.counter_h, cfg.counter_h + it.h,
                             "+x"))
    _place_overhead(sp)
    if cfg.shape == "island":              # no wall behind: the back bar's back is finished
        sp.parts.append(Part("back_panel", 0.0, sp.L, -0.75, 0.0, 0.0, cfg.back_h, "-y", label=u"Finished back"))
    if cfg.end_kind == "panel":
        sp.parts.append(Part("end_panel", 0.0, 2.0, cfg.ya, yc, 0.0, cfg.counter_h, "+x", label=u"End panel"))
    r = I["recept"]
    for p in list(sp.powered):
        if p.key == "dt_pos" and cfg.drive_here == "back":
            q = Part("recept", p.x - r.w / 2.0, p.x + r.w / 2.0, 0.0, r.d, cfg.back_base_h + 6.0,
                     cfg.back_base_h + 6.0 + r.h, "+y", of=p)
        elif p.key == "dt_pos":
            q = Part("recept", 0.0, r.d, cfg.ya + 6.0 - r.w / 2.0, cfg.ya + 6.0 + r.w / 2.0, C.OUTLET_Z,
                     C.OUTLET_Z + r.h, "+x", of=p)
        else:                              # in the counter's back, under the top
            q = Part("recept", p.x - r.w / 2.0, p.x + r.w / 2.0, yc - r.d, yc, C.OUTLET_Z, C.OUTLET_Z + r.h, "-y", of=p)
        sp.parts.append(q)


def _row(x0, x1, pitch):
    n = max(1, int(round((x1 - x0) / pitch)))
    return [x0 + (x1 - x0) * (k + 0.5) / n for k in range(n)]


def _place_overhead(sp):
    """Lights, cameras and the glazing over the counter; the switches inside the gate. Before the mirror."""
    cfg = sp.cfg
    yc, yf, top = cfg.yc, cfg.yf, cfg.clg_h
    front = [s for s in sp.segs if s.kind not in C.NO_TOP]
    x0, x1 = min(s.x0 for s in front), max(s.x1 for s in front)
    if cfg.lighting == "pendant":
        low = min(C.PENDANT_LOW, top - 12.0)
        ym = (yc + yf) / 2.0
        for x in _row(x0, x1, C.PENDANT_PITCH):
            sp.parts.append(Part("pendant", x - 6.0, x + 6.0, ym - 6.0, ym + 6.0, low, top))
    elif cfg.lighting == "panel":
        y1 = min(yc + cfg.counter_d / 2.0 + 12.0, yf - 2.0)
        for x in _row(x0, x1, C.PANEL_PITCH):
            sp.parts.append(Part("panel", x - 24.0, x + 24.0, y1 - 24.0, y1, top - 3.0, top))
    fx0, fx1 = floor_x(sp)
    if cfg.lighting != "none" and cfg.queue >= 30.0 and fx1 - fx0 >= 48.0:     # the customers' floor: a row of panels
        ym = yf + min(cfg.queue, 96.0) / 2.0
        for x in _row(fx0, fx1, C.PANEL_PITCH):
            sp.parts.append(Part("panel", x - 24.0, x + 24.0, ym - 12.0, ym + 12.0, top - 3.0, top))
    if cfg.cameras and sp.segs_of("pos"):
        ya = (cfg.ya + yc) / 2.0
        xs = [s.x for s in sp.segs_of("pos")]
        safe = [b for b in sp.bases if b.kind == "back_safe"]
        xb = safe[0].x if safe else sp.L / 2.0
        xs.append(xb if min(abs(xb - x) for x in xs) > 24.0 else min(xb + 48.0, sp.L - 6.0))
        for k, x in enumerate(xs):
            yy = ya if k < len(xs) - 1 else min(cfg.back_d / 2.0 + 6.0, ya - 6.0)
            sp.parts.append(Part("camera", x - 3.0, x + 3.0, yy - 3.0, yy + 3.0, top - 5.0, top, n=k + 1))
    if cfg.glazing:
        for s in front:
            z0 = s.h
            if s.kind == "pos":
                z0 = max(s.h, C.LEDGE_H if cfg.ledge else s.h) + C.PASS_H
            elif s.ada:
                z0 = s.h + C.PASS_H
            if top - z0 > 12.0:
                sp.parts.append(Part("glazing", s.x0, s.x1, yf - 1.0, yf, z0, top, label=u"Security glazing", n=0))
    if cfg.wing == "side":
        return
    gate = sp.segs_of("gate")
    xg = gate[0].x0 - 8.0 if gate else sp.L - 8.0          # inside the gate, on the cashiers' side
    sp.parts.append(Part("switch", xg - 2.0, xg + 2.0, yc - 1.0, yc, C.SWITCH_Z[0], C.SWITCH_Z[1], "-y"))


# ---------------------------------------------------------------------------------------------------------------------
# 6. The clear floor
# ---------------------------------------------------------------------------------------------------------------------
def floor_x(sp):
    """(x0, x1) of the customers' floor in front of this wing, before the mirror: an L's corner floor is the second
    wing's; the second wing's is in front of its own counter."""
    cfg = sp.cfg
    x0 = cfg.yf + cfg.queue if (cfg.is_l and cfg.wing == "main") else 0.0
    x1 = sp.L - (cfg.yf - cfg.back_d) if cfg.wing == "side" else sp.L
    return x0, x1


def _place_zones(sp):
    cfg = sp.cfg
    sp.zones.append(Zone(u"Cashiers' aisle", "info", 0.0, sp.L, cfg.ya, cfg.yc, C.REFS["work"]))
    x0, x1 = floor_x(sp)
    if x1 - x0 > 12.0:
        sp.zones.append(Zone(u"Customers' floor", "info", x0, x1, cfg.yf, cfg.yf + cfg.queue, C.REFS["route"]))
    if cfg.shape == "island":
        sp.zones.append(Zone(u"Route behind the island", "info", 0.0, sp.L, -C.ROUTE_BEHIND, 0.0, C.REFS["route"]))
    w, d = C.ADA_CFS
    for s in sp.segs:
        if s.ada:
            c = min(max(s.x, w / 2.0), sp.L - w / 2.0)
            sp.zones.append(Zone(u"Clear floor space: {0}".format(s.name.lower()), "ada", c - w / 2.0, c + w / 2.0,
                                 cfg.yf, cfg.yf + d, C.REFS["cfs"]))


def _mirror(sp):
    L = sp.L
    for o in sp.segs + sp.bays + sp.bases:
        o.x0 = L - o.x0 - o.w
    for o in sp.tops + sp.parts + sp.zones:
        o.x0, o.x1 = L - o.x1, L - o.x0
    for p in sp.parts:
        p.face = {"+x": "-x", "-x": "+x"}.get(p.face, p.face)


def plan(cfg):
    sp = Space(cfg)
    _place_front(sp)
    _place_tops_and_bases(sp)
    _place_back(sp)
    _place_parts(sp)
    _place_zones(sp)
    if cfg.gate_side == "left":
        _mirror(sp)
    if cfg.length and cfg.length < sp.need - 0.01:
        sp.notes.append(u"What is asked for takes {0}; the run given is {1}.".format(
            C.fmt_ft_in(sp.need), C.fmt_ft_in(cfg.length)))
    return sp


class Wing(object):
    """A planned run and where it stands in the main wing's frame (inches): its origin, and its x and y directions
    as (x, y) in the main frame. The main wing's place is the identity."""

    def __init__(self, sp, origin=(0.0, 0.0), u=(1.0, 0.0), v=(0.0, 1.0)):
        self.sp, self.origin, self.u, self.v = sp, origin, u, v

    def to_main(self, x, y):
        return (self.origin[0] + self.u[0] * x + self.v[0] * y, self.origin[1] + self.u[1] * x + self.v[1] * y)


def side_cfg(cfg):
    """The second wing of an L: the food counter (and its hand sink) and displays, slatwall behind; no registers."""
    return cfg.copy(wing="side", n_tobacco=0, lottery_bins=0, safe=False, gate=False, length=None, order=None,
                    removed=[], cameras=False)


def plan_all(cfg):
    """[Wing]: the main run, and the second wing of an L. The main wing's corner is at its end away from the gate;
    the second wing runs from the main wing's back bar along the other wall, its counter facing the same floor."""
    main = plan(cfg.copy(wing="main"))
    out = [Wing(main)]
    if cfg.is_l:
        side = plan(side_cfg(cfg))
        b = cfg.back_d
        if cfg.shape == "L":               # corner at the main wing's x 0; the side wing's x = L at the corner
            out.append(Wing(side, (0.0, b + side.L), (0.0, -1.0), (1.0, 0.0)))
        else:                              # corner at the main wing's x = L; the side wing's x 0 at the corner
            out.append(Wing(side, (main.L, b), (0.0, 1.0), (-1.0, 0.0)))
    return out
