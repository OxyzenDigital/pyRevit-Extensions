# -*- coding: utf-8 -*-
"""Calculation sheet of a walk-in cooler as data: the tables, their CSV text and their layout on paper.

tables(...)  the engine's numbers as tables (design conditions, load, equipment, pipes, circuits, code checks)
to_csv(...)  the same tables as CSV text, numbers unformatted so a spreadsheet can use them
layout(...)  where every text and line goes, in inches on paper; calcview.py draws it in a drafting view

Nothing is calculated here that the engine (loadcalc, electrical, rules) has not already calculated.
Pure Python (IronPython 2.7 / CPython 3).
"""

from walkincooler import catalog as C
from walkincooler import rules as R

TITLE = u"WALK-IN COOLER CALCULATIONS"
STATUS = {R.FAIL: u"FIX", R.WARN: u"WARNING", R.INFO: u"NOTE", R.PASS: u"OK"}
LOAD_GROUPS = (("transmission", u"Transmission"), ("infiltration", u"Infiltration"), ("product", u"Product"),
               ("misc", u"Lights, people, fans"))


class Col(object):
    """width_in: on paper. dec: decimals of the column's numbers. right: right-aligned."""

    def __init__(self, head, width_in, dec=None):
        self.head, self.width_in, self.dec = head, width_in, dec
        self.right = dec is not None


class Table(object):
    """side 0 / 1: left or right half of the sheet. bold: indexes of total rows. A cell is text, a number or None."""

    def __init__(self, title, cols, side):
        self.title, self.cols, self.side = title, cols, side
        self.rows, self.bold = [], set()

    def add(self, *cells, **kw):
        if kw.get("bold"):
            self.bold.add(len(self.rows))
        self.rows.append(cells)


def _is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def cell_text(v, dec):
    """Text of a cell on the drawing (thousands separated)."""
    if v is None:
        return u""
    if _is_num(v):
        return u"{0:,.{1}f}".format(float(v), dec or 0)
    return u"{0}".format(v)


def _ft(x):
    inches = int(round(float(x) * 12.0 * 16.0)) / 16.0
    feet = int(inches // 12)
    return u"{0}'-{1:g}\"".format(feet, inches - 12 * feet)


def _conditions(d, sel, refrigerant):
    t = Table(u"DESIGN CONDITIONS", [Col(u"Item", 3.6), Col(u"Value", 6.9)], 0)
    panel = C.panel_for(d.panel_in)
    bt, prod = d.bt, C.PRODUCTS[d.product]
    t.add(u"Box", u"{0}, {1:.0f} °F design, food at {2:.0f} °F or below".format(bt.label, float(bt.design_f),
                                                                              float(bt.max_f)))
    if d.wings:
        t.add(u"Inside size", u"L: wings {0}, {1} high, {2:,.0f} ft² floor, {3:,.0f} ft³".format(
            u" and ".join(u"{0} x {1}".format(_ft(w.length), _ft(w.depth)) for w in d.wings), _ft(d.height_ft),
            d.floor_area, d.volume))
    else:
        t.add(u"Inside size (W x D x H)", u"{0} x {1} x {2}, {3:,.0f} ft² floor, {4:,.0f} ft³".format(
            _ft(d.width_ft), _ft(d.depth_ft), _ft(d.height_ft), d.floor_area, d.volume))
    t.add(u"Panels", u"{0:g}\" insulated, R {1:g} used for the load".format(float(d.panel_in), float(panel.r_design)))
    t.add(u"Floor", u"Insulated as the panels" if d.floor_insulated else
          u"Not insulated, R {0:g}".format(float(d.uninsulated_floor_r)))
    t.add(u"Display doors", u"{0} at {1:g}\" x {2:g}\", {3:,.0f} Btu/h each".format(
        d.display_doors, float(d.door_w_in), float(d.door_h_in), float(C.GLASS_DOOR_BTUH[d.box_type])))
    t.add(u"Air entering", u"{0:.0f} °F, {1:.0f} % RH; usage: {2}".format(d.inflow_f, 100.0 * d.inflow_rh,
                                                                         C.USAGE[d.usage][0]))
    t.add(u"Product", prod.label)
    t.add(u"Safety factor, run time", u"{0:.0f} %, {1:.0f} h per day".format(100.0 * d.safety, float(d.runtime)))
    t.add(u"Evaporator TD, suction", u"{0:.0f} °F TD, {1:.0f} °F saturated suction".format(float(d.td), float(d.sst_f)))
    t.add(u"Condensing unit ambient", u"{0:.0f} °F on the roof".format(d.roof_ambient_f))
    gwp, safety = C.REFRIGERANTS.get(refrigerant, (None, None))
    t.add(u"Refrigerant", refrigerant if gwp is None else
          u"{0}, GWP {1:,.0f}, class {2}".format(refrigerant, float(gwp), safety))
    return t


def _load(d, load):
    t = Table(u"REFRIGERATION LOAD", [Col(u"Item", 3.6), Col(u"Basis", 5.3), Col(u"Btu / 24 h", 1.6, 0)], 0)
    for key, title in LOAD_GROUPS:
        lines = [l for l in load.lines if l.group == key]
        for l in lines:
            t.add(l.label, l.note, l.btu_day)
        if len(lines) > 1:
            t.add(title, u"Subtotal", load.group_total(key), bold=True)
    t.add(u"All loads", None, load.subtotal, bold=True)
    t.add(u"Safety factor", u"{0:.0f} %".format(100.0 * d.safety), load.safety_btu)
    t.add(u"Total per day", None, load.total_day, bold=True)
    q = Table(u"REQUIRED CAPACITY", [Col(u"Item", 3.6), Col(u"Basis", 5.3), Col(u"Btu / h", 1.6, 0)], 0)
    q.add(u"Box", u"Total per day / {0:.0f} h run time".format(float(load.run_hours)), load.box_btuh)
    q.add(u"Display doors", u"{0} doors".format(d.display_doors), load.doors_btuh)
    q.add(u"Required", None, load.required_btuh, bold=True)
    return [t, q]


def _equipment(d, sel):
    t = Table(u"EQUIPMENT", [Col(u"Item", 2.1), Col(u"Model", 2.9), Col(u"Qty", 0.6, 0), Col(u"Rated at", 2.5),
                             Col(u"Btu / h", 1.2, 0), Col(u"Margin %", 1.2, 0)], 0)
    need = sel.load.required_btuh

    def row(what, unit, n, at, cap):
        t.add(what, unit.model if unit is not None else u"None", n, at, cap if unit is not None else None,
              100.0 * (cap / need - 1.0) if unit is not None and need > 0 else None)
    row(u"Unit cooler", sel.evaporator, sel.evap_count, u"{0:.0f} °F TD".format(float(d.td)), sel.evap_btuh)
    row(u"Condensing unit", sel.condensing_unit, 1 if sel.condensing_unit is not None else 0,
        u"{0:.0f} °F suction, {1:.0f} °F air".format(float(sel.sst_f), float(sel.ambient_f)), sel.cu_btuh)
    return t


def _pipes(nets):
    t = Table(u"REFRIGERANT AND DRAIN PIPES", [Col(u"Line", 3.6), Col(u"Size", 4.9), Col(u"Length ft", 2.0, 1)], 0)
    for n in nets:
        t.add(n.system.capitalize(), u"{0:g}\" OD".format(float(n.od_in)) if n.system != "condensate" else u"3/4\"",
              n.length())
    return t


def _circuits(elec):
    t = Table(u"ELECTRICAL CIRCUITS", [Col(u"Circuit", 1.9), Col(u"Serves", 3.1), Col(u"Volts", 0.6, 0),
                                       Col(u"Poles", 0.6, 0), Col(u"VA", 0.8, 0), Col(u"Amps", 0.7, 1),
                                       Col(u"MCA", 0.6, 1), Col(u"Breaker", 0.8, 0), Col(u"Conductor", 1.4)], 1)
    for c in elec.circuits:
        mca = next((i.mca for i in c.items if i.mca is not None), None)
        t.add(c.label, u"; ".join(i.label for i in c.items), c.volts, c.poles, c.va, c.amps, mca, c.breaker,
              C.fmt_awg(c.conductor))
    t.add(u"Connected load", None, None, None, elec.total_va(), None, None, None, None, bold=True)
    return t


def _checks(findings):
    t = Table(u"CODE CHECKS", [Col(u"Result", 1.0), Col(u"Check", 5.9), Col(u"Reference", 3.6)], 1)
    for f in findings:
        t.add(STATUS[f.status], f.title + (u". " + f.detail if f.detail else u""), f.ref)
    return t


def _panels(pieces):
    from walkincooler import panels as PN
    t = Table(u"INSULATED PANELS TO ORDER", [Col(u"Piece", 4.4), Col(u"Size", 3.0), Col(u"Qty", 0.8, 0), Col(u"", 2.3)], 0)
    for p in pieces:
        t.add(p.kind, PN.size_text(p), p.qty, u"standard" if p.standard else u"cut to size")
    std, cut = PN.totals(pieces)
    t.add(u"Total", u"{0} standard, {1} cut to size".format(std, cut), std + cut, None, bold=True)
    return t


def tables(d, sel, elec, findings, refrigerant, nets=(), panels=()):
    """[Table] for a loadcalc.BoxDesign, its Selection, electrical result and code findings."""
    out = [_conditions(d, sel, refrigerant)] + _load(d, sel.load) + [_equipment(d, sel)]
    if nets:
        out.append(_pipes(nets))
    if panels:
        out.append(_panels(panels))
    return out + [_circuits(elec), _checks(findings)]


def heading(project, basis, date):
    """Lines under the title."""
    return [x for x in (project, basis, date) if x]


NOTES = (C.REFS["load_method"],
         u"Equipment, pipe and electrical values are typical, not a manufacturer's nameplate. The equipment "
         u"table is laid out like Heatcraft / Bohn published data: unit coolers at 10 \u00b0F TD, condensing units "
         u"read from a capacity table by suction temperature and ambient. Confirm them with the manufacturer's "
         u"selection before ordering.")


# ---------------------------------------------------------------------------------------------------------------------
# CSV
# ---------------------------------------------------------------------------------------------------------------------
def _csv_cell(v):
    if v is None:
        return u""
    if _is_num(v):
        return u"{0:g}".format(v) if v == int(v) and abs(v) < 1e5 else u"{0:.2f}".format(float(v))
    v = u"{0}".format(v)
    return u'"{0}"'.format(v.replace(u'"', u'""')) if any(ch in v for ch in u',"\r\n') else v


def to_csv(tabs, head):
    rows = [[TITLE]] + [[h] for h in head]
    for t in tabs:
        rows += [[], [t.title], [c.head for c in t.cols]] + [list(r) for r in t.rows]
    rows += [[]] + [[n] for n in NOTES]
    return u"".join(u",".join(_csv_cell(v) for v in r) + u"\r\n" for r in rows)


# ---------------------------------------------------------------------------------------------------------------------
# Layout on paper (inches; x right, y down from the top-left corner)
# ---------------------------------------------------------------------------------------------------------------------
TEXT_IN = 3.0 / 32.0
HEAD_IN = 1.0 / 8.0
TITLE_IN = 3.0 / 16.0
CHAR_W = 0.80                 # average character width / text size (Arial in Revit, with some room)
LINE_H = 1.65                 # line pitch / text size
PAD = 0.05                    # cell padding
HALF_W = 10.5                 # width of each half; every table's columns add up to it
GAP = 0.5


class Text(object):
    def __init__(self, x, y, text, size, bold=False, right=False):
        self.x, self.y, self.text, self.size, self.bold, self.right = x, y, text, size, bold, right


def wrap(text, width_in, size=TEXT_IN):
    """Lines of text that fit width_in."""
    n = max(4, int(width_in / (CHAR_W * size)))
    lines, cur = [], u""
    for word in text.split():
        while len(word) > n:                       # longer than the cell: cut it
            if cur:
                lines.append(cur)
                cur = u""
            lines.append(word[:n])
            word = word[n:]
        if cur and len(cur) + 1 + len(word) > n:
            lines.append(cur)
            cur = word
        else:
            cur = (cur + u" " + word) if cur else word
    return lines + [cur] if cur or not lines else lines


def layout(tabs, head):
    """(texts, lines, height): [Text], [(x0, y0, x1, y1)] and the total height."""
    texts, lines = [Text(0.0, 0.0, TITLE, TITLE_IN, True)], []
    y0 = TITLE_IN * LINE_H
    for h in head:
        texts.append(Text(0.0, y0, h, TEXT_IN))
        y0 += TEXT_IN * LINE_H
    ys = [y0 + 0.15, y0 + 0.15]
    pitch = TEXT_IN * LINE_H
    for t in tabs:
        x0, y = t.side * (HALF_W + GAP), ys[t.side]
        texts.append(Text(x0, y, t.title, HEAD_IN, True))
        y += HEAD_IN * LINE_H
        top = y
        lines.append((x0, y, x0 + HALF_W, y))
        for k, row in enumerate([[c.head for c in t.cols]] + t.rows):
            cells = [wrap(cell_text(v, c.dec), c.width_in - 2 * PAD) for v, c in zip(row, t.cols)]
            x = x0
            for c, ls in zip(t.cols, cells):
                for i, s in enumerate(ls):
                    if s:
                        texts.append(Text(x + c.width_in - PAD if c.right else x + PAD, y + PAD + i * pitch, s, TEXT_IN,
                                          k == 0 or (k - 1) in t.bold, c.right))
                x += c.width_in
            y += max(len(ls) for ls in cells) * pitch + 2 * PAD
            lines.append((x0, y, x0 + HALF_W, y))
        x = x0
        for w in [0.0] + [c.width_in for c in t.cols]:
            x += w
            lines.append((x, top, x, y))
        ys[t.side] = y + 0.2
    y = max(ys)
    for n in NOTES:
        for s in wrap(n, 2 * HALF_W + GAP):
            texts.append(Text(0.0, y, s, TEXT_IN))
            y += pitch
    return texts, lines, y


# ---------------------------------------------------------------------------------------------------------------------
# Pages: the tables flowed in columns over sheets of a given drawing area, at the same text size

COL_MIN_W = 6.5               # the narrowest column; a table's own columns scale to the column width
SHEET_11X17 = (14.0, 9.4)     # drawing area of an 11 x 17 sheet inside its border and title strip, inches


def _blocks(t, col_w):
    """The table as (title, header row, body rows) blocks of (texts, lines, height), drawn at x = y = 0."""
    k = col_w / sum(c.width_in for c in t.cols)
    cols = [Col(c.head, c.width_in * k, c.dec) for c in t.cols]
    pitch = TEXT_IN * LINE_H

    def row(cells_row, bold):
        cells = [wrap(cell_text(v, c.dec), c.width_in - 2 * PAD) for v, c in zip(cells_row, cols)]
        texts, x = [], 0.0
        for c, ls in zip(cols, cells):
            for i, s_ in enumerate(ls):
                if s_:
                    texts.append(Text(x + c.width_in - PAD if c.right else x + PAD, PAD + i * pitch, s_, TEXT_IN, bold,
                                      c.right))
            x += c.width_in
        return texts, max(len(ls) for ls in cells) * pitch + 2 * PAD
    head = row([c.head for c in cols], True)
    body = [row(r, k_ in t.bold) for k_, r in enumerate(t.rows)]
    return cols, head, body


class _Flow(object):
    """Places blocks down columns of a page, and on to the next column and page."""

    def __init__(self, page_w, page_h, top):
        n = max(1, int((page_w + GAP) / (COL_MIN_W + GAP)))
        self.col_w = min(HALF_W, (page_w - (n - 1) * GAP) / n)
        self.n, self.page_h, self.top = n, page_h, top
        self.pages = [([], [], 0.0)]
        self.col, self.y = 0, top

    def x0(self):
        return self.col * (self.col_w + GAP)

    def room(self):
        return self.page_h - self.y

    def next(self):
        self.col += 1
        if self.col >= self.n:
            self.pages.append(([], [], 0.0))
            self.col = 0
        self.y = 0.0 if len(self.pages) > 1 else self.top

    def put(self, texts, lines, h, after=0.0):
        x0, y0 = self.x0(), self.y
        tx, ln, hh = self.pages[-1]
        tx += [Text(t.x + x0, t.y + y0, t.text, t.size, t.bold, t.right) for t in texts]
        ln += [(a + x0, b + y0, c + x0, d + y0) for a, b, c, d in lines]
        self.y += h + after
        self.pages[-1] = (tx, ln, max(hh, self.y - after))


def pages(tabs, head, page_w=SHEET_11X17[0], page_h=SHEET_11X17[1]):
    """[(texts, lines, height)]: the calculation flowed down columns as wide as the page allows (each at least
    COL_MIN_W), on as many pages as it needs. A table too long for the room left goes on in the next column under
    its title with "(continued)" and its header row again."""
    pitch = TEXT_IN * LINE_H
    top = [Text(0.0, 0.0, TITLE, TITLE_IN, True)]
    y0 = TITLE_IN * LINE_H
    for h in head:
        top.append(Text(0.0, y0, h, TEXT_IN))
        y0 += pitch
    f = _Flow(page_w, page_h, y0 + 0.15)
    f.put(top, [], 0.0)
    title_h = HEAD_IN * LINE_H
    for t in tabs:
        cols, hrow, body = _blocks(t, f.col_w)
        first = True
        i = 0
        while i < len(body) or first:
            need = title_h + hrow[1] + (body[i][1] if i < len(body) else 0.0)
            if f.room() < need and f.y > 0.2:
                f.next()
            texts = [Text(0.0, 0.0, t.title + (u"" if first else u" (continued)"), HEAD_IN, True)]
            lines = [(0.0, title_h, f.col_w, title_h)]
            y = title_h
            rows = [hrow]
            while i < len(body) and (y + hrow[1] + sum(r[1] for r in rows[1:]) + body[i][1] <= f.room() or len(rows) == 1):
                rows.append(body[i])
                i += 1
            for tx, h in rows:
                texts += [Text(a.x, a.y + y, a.text, a.size, a.bold, a.right) for a in tx]
                y += h
                lines.append((0.0, y, f.col_w, y))
            x = 0.0
            for w in [0.0] + [c.width_in for c in cols]:
                x += w
                lines.append((x, title_h, x, y))
            f.put(texts, lines, y, 0.2)
            first = False
    for n in NOTES:
        for s_ in wrap(n, f.col_w):
            if f.room() < pitch:
                f.next()
            f.put([Text(0.0, 0.0, s_, TEXT_IN)], [], pitch)
    out = []
    for texts, lines, h in f.pages:
        if texts:
            out.append((texts, lines, h))
    return out
