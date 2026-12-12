# -*- coding: utf-8 -*-
"""CPython verification suite for Auto Dimension (lib/autodim rules + planner).

Run:  python dev_tools/verify_autodim.py
"""

import os
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO_ROOT, "ODI.extension", "lib"))

from autodim import planner as PL  # noqa: E402
from autodim import rules as R  # noqa: E402

FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
    print(("ok    " if cond else "FAIL  ") + msg)


def near(a, b, tol=1e-6):
    return all(abs(p - q) < tol for p, q in zip(a, b))


# --- rules -----------------------------------------------------------------
for d in R.DISCIPLINES:
    rs = R.RULESETS[d]
    check(rs.rule("grid_chain") is not None and rs.rule("grid_overall") is not None,
          "{0}: has the shared grid rules".format(d))
    check(len(set(r.key for r in rs.rules)) == len(rs.rules), "{0}: rule keys unique".format(d))
    check(all(r.kind in R.BUILT + R.PLANNED for r in rs.rules), "{0}: every rule kind known".format(d))
    check(all(set(r.tiers) <= set(R.TIERS) and set(r.views) <= set(R.VIEW_KINDS) for r in rs.rules),
          "{0}: every rule's tiers and view kinds known".format(d))

check(R.detect_discipline("Mechanical", u"Plumbing", u"Level 1") == (R.PLUMB, False),
      "sub-discipline Plumbing beats Mechanical")
check(R.detect_discipline("Mechanical", u"", u"LEVEL 1 - HVAC PLAN") == (R.MECH, False), "HVAC in name -> Mechanical")
check(R.detect_discipline("Structural", u"", u"Level 2") == (R.STRUCT, False), "view discipline used without hints")
check(R.detect_discipline("Coordination", u"", u"Level 1")[1] is True, "Coordination view: ask the user")
check(R.detect_discipline("Coordination", u"", u"Level 1", u"plumbing") == (R.PLUMB, False),
      "ODI Dim Rules on the view decides, no question")
check(abs(R.paper_to_model(1.0, 96) - 8.0) < 1e-9, "1\" on paper at 1/8\" = 8 ft")

check(R.tier(384) == R.SMALL and R.tier(192) == R.PLAN and R.tier(48) == R.PLAN, "scale tiers: 1/16 to 1/4 are plans")
check(R.tier(24, parent_scale=48) == R.ENLARGED and R.tier(48, parent_scale=48) == R.PLAN, "enlarged = parent at a smaller scale")
check(R.view_kind(False, u"ROOF PLAN") == R.ROOF and R.view_kind(True) == R.CEILING
      and R.view_kind(False, u"Level 1", u"Level 1") == R.FLOOR, "view kinds")
arch = R.RULESETS[R.ARCH]
small = [r.key for r in arch.for_view(R.SMALL, R.FLOOR)]
check("arch_ext_openings" not in small and "arch_ext_edges" in small, "small scale: edges, no openings")
check([r.key for r in arch.for_view(R.ENLARGED, R.FLOOR) if r.kind == "callout"] == ["arch_callout"],
      "enlarged views get the datum-wall callout rule")
md_, pp_ = R.RULESETS[R.MECH].rule("mech_ducts"), R.RULESETS[R.PLUMB].rule("plb_pipes")
check(md_.built and md_.kind == "main" and md_.min_size_in == 12.0 and pp_.built and pp_.min_size_in == 4.0,
      "mains: ducts 12\" and up, pipes 4\" and up, centreline to grid")
# two pieces of one main with a fitting gap, and a parallel branch: one string per run, to the nearest grid
mg = PL.families([PL.GridLine(1, (-5, 0), (65, 0), name="A"), PL.GridLine(2, (-5, 30), (65, 30), name="B"),
                  PL.GridLine(3, (0, -5), (0, 35), name="1")], 1.0 / 256)
mm = [PL.Main(201, (2, 7.5), (20, 7.5), 0.5), PL.Main(202, (20.6, 7.5), (50, 7.5), 0.5),
      PL.Main(203, (5, 26), (40, 26), 0.5), PL.Main(204, (10, 0.01), (30, 0.01), 0.5),
      PL.Main(205, (10, 10), (20, 20), 0.5)]
check(len(PL.main_runs(mm[:2] + mm[2:3])) == 2, "collinear pieces across a fitting are one run")
mdims, mskip = PL.mains_to_grid(mg, mm, md_, 96, R.paper_to_model, 0.125)
check(len(mdims) == 2 and mskip == [205] and
      sorted((d.refs[0], d.refs[1]) for d in mdims) == [(("grid", 1), ("main", 202, "cl")),
                                                         (("main", 203, "cl"), ("grid", 2))] and
      all(abs(abs(d.at_u[1] - d.at_u[0]) - v) < 1e-9 for d, v in zip(sorted(mdims, key=lambda d: d.a[1]), (7.5, 4.0))),
      "mains: one string per run across its longest piece; on a grid none; diagonal reported")
check("mech_roof" in [r.key for r in R.RULESETS[R.MECH].for_view(R.PLAN, R.ROOF)]
      and "mech_roof" not in [r.key for r in R.RULESETS[R.MECH].for_view(R.PLAN, R.FLOOR)],
      "roof penetrations only on roof plans")
mech, plb = R.RULESETS[R.MECH], R.RULESETS[R.PLUMB]
check(mech.rule("mech_curbs").built and mech.rule("mech_curbs").kind == "to_edge"
      and "mech_curbs" in [r.key for r in mech.for_view(R.PLAN, R.ROOF)], "roof curbs: edge to grid, roof plans")
check(mech.rule("mech_curbs").takes(u"curb", u"") and mech.rule("mech_curbs").takes(u"", u"RTU Curb 48x48")
      and not mech.rule("mech_curbs").takes(u"", u"Exhaust Fan"), "the curbs rule takes curbs only")
check(not mech.rule("mech_roof").takes(u"", u"Roof Curb") and mech.rule("mech_roof").takes(u"", u"Exhaust Fan"),
      "roof penetrations leave curbs to the curbs rule")
check(plb.rule("plb_drains").takes(u"cleanout", u"") and plb.rule("plb_drains").takes(u"", u"Floor Drain - 4in")
      and plb.rule("plb_drains").takes(u"", u"Wall Clean Out") and not plb.rule("plb_drains").takes(u"", u"Lavatory"),
      "floor drains, floor sinks and cleanouts by key or name")
check(not plb.rule("plb_fixtures").takes(u"floor_sink", u"") and plb.rule("plb_fixtures").takes(u"", u"Lavatory"),
      "fixtures leave drains and floor sinks to their own rule")
check("OST_PipeFitting" in plb.rule("plb_drains").categories, "cleanouts modelled as pipe fittings are read")
check(R.needs_finish_faces(u"CORRIDOR 104") and R.needs_finish_faces(u"Office", flagged=True)
      and not R.needs_finish_faces(u"Office"), "egress / clearance rooms measure finish to finish")

# --- grids: 3 vertical (A,B,C at x=0,20,45) bubbles on top, 2 horizontal (1,2 at y=0,30) bubbles left
V = [PL.GridLine(1, (0, -10), (0, 40), False, True, u"A"),
     PL.GridLine(2, (20, 40), (20, -10), True, False, u"B"),       # drawn the other way
     PL.GridLine(3, (45, -10), (45, 38), False, True, u"C"),       # shorter
     PL.GridLine(9, (20.001, -10), (20.001, 40), False, True, u"B dup")]
H = [PL.GridLine(4, (-10, 0), (55, 0), True, False, u"1"),
     PL.GridLine(5, (-10, 30), (55, 30), True, False, u"2")]
fams = PL.families(V + H, 1.0 / 256.0)
check(len(fams) == 2, "two grid families")
fv = [f for f in fams if PL.parallel(f.d, (0, 1))][0]
fh = [f for f in fams if PL.parallel(f.d, (1, 0))][0]
check([g.id for _, g in fv.rows] == [1, 2, 3], "vertical grids sorted by x, duplicate dropped")
check(fv.sides("bubbles") == ["max"], "vertical grids dimensioned at the bubble (top) end")
check(fh.sides("bubbles") == ["min"], "horizontal grids dimensioned at the bubble (left) end")
check(fv.sides("both") == ["min", "max"], "sides=both gives both ends")

scale = 96
chain = PL.grid_chain(fams, R.RULESETS[R.ARCH].rule("grid_chain"), scale, R.paper_to_model)
cv = [d for d in chain if d.refs[0] == ("grid", 1)][0]
check([r[1] for r in cv.refs] == [1, 2, 3], "chain refs in order")
check(abs(cv.a[1] - (38 - 8)) < 1e-6 and abs(cv.b[1] - 30) < 1e-6,
      "chain 1\" (8 ft) inside the shortest grid's top end")
check(near((min(cv.a[0], cv.b[0]), max(cv.a[0], cv.b[0])), (0, 45)), "chain spans first to last grid")
ch = [d for d in chain if d.refs[0] == ("grid", 4)][0]
check(abs(ch.a[0] - (-10 + 8)) < 1e-6, "horizontal chain at the left end")

ov = PL.grid_overall(fams, R.RULESETS[R.ARCH].rule("grid_overall"), scale, R.paper_to_model)
check(len(ov) == 1 and [r[1] for r in ov[0].refs] == [1, 3], "overall only where there are 3+ grids")

# --- to_grid -----------------------------------------------------------------
items = [PL.Item(100, (23, 12)),                       # 3 ft off B, 12 ft off 1
         PL.Item(101, (45, 30)),                       # on C and on 2: no dims
         PL.Item(102, (10, 10), (0.7071, 0.7071), (-0.7071, 0.7071))]   # rotated 45
rule = R.RULESETS[R.STRUCT].rule("str_columns")
dims, skipped = PL.to_grid(fams, items, rule, scale, R.paper_to_model, 0.125)
check(skipped == [102], "rotated element reported, not dimensioned")
d100 = [d for d in dims if any(r[1] == 100 for r in d.refs)]
check(len(d100) == 2, "off-grid column gets a dimension each way")
dx = [d for d in d100 if ("grid", 2) in d.refs][0]
check(("item", 100, "LR") in dx.refs, "x-dimension uses the center left/right plane")
check(near(sorted([dx.a[0], dx.b[0]]), [20, 23]), "x-dimension from grid B to column")
dy = [d for d in d100 if ("grid", 4) in d.refs][0]
check(("item", 100, "FB") in dy.refs, "y-dimension uses the center front/back plane")
check(not [d for d in dims if any(r[1] == 101 for r in d.refs)], "on-grid column gets nothing")

# --- re-run adds nothing; both ends kept -------------------------------------
both = R.Rule("x", "grid_chain", u"x", paper_offset_in=1.0, sides="both")
two = PL.grid_chain([fv], both, scale, R.paper_to_model)
check(len(PL.drop_existing(two, [], 2.0)) == 2, "chains at both ends are not duplicates of each other")
existing = [(d.key(), d.a, d.b) for d in chain + dims]
check(PL.drop_existing(chain + dims, existing, 2.0) == [], "running again adds nothing")
moved = [(d.key(), (d.a[0] + 0.5, d.a[1] + 0.5), (d.b[0] + 0.5, d.b[1] + 0.5)) for d in chain]
check(PL.drop_existing(chain, moved, 2.0) == [], "a slightly nudged dimension still counts")

# --- exterior strings: 60x40 box, wall core faces 0.2 ft outside the location lines, finish 0.5 ft ----------
W = [PL.FWall(11, (0, 40), (60, 40), (0, 1), 40.2, 40.5, 1.0),     # top
     PL.FWall(12, (0, 0), (60, 0), (0, -1), 0.2, 0.5, 1.0),        # bottom
     PL.FWall(13, (0, 0), (0, 40), (-1, 0), 0.2, 0.5, 1.0),        # left
     PL.FWall(14, (60, 0), (60, 40), (1, 0), 60.2, 60.5, 1.0)]     # right
OPS = [PL.Opening(21, 11, (15, 40), 3.0), PL.Opening(22, 11, (40, 40), 3.0, bx=(-1, 0))]
arch = R.RULESETS[R.ARCH]
ranks = dict((r.rank, r) for r in arch.rules if r.kind == "exterior")
first, gap = R.paper_to_model(0.5, 96), R.paper_to_model(0.375, 96)
ext, outline = PL.exterior(W, OPS, R.PLAN, ranks, 96, R.paper_to_model, first, gap, R.SMALL)
top = [d for d in ext if abs(d.a[1] - d.b[1]) < 1e-9 and d.a[1] > 40]
by_rank = dict((d.rule_key, d) for d in top)
s1, s2, s3 = by_rank.get("arch_ext_openings"), by_rank.get("arch_ext_edges"), by_rank.get("arch_ext_overall")
check(s1 is not None and s1.refs == [("open", 21, "L"), ("open", 21, "R"), ("open", 22, "R"), ("open", 22, "L")],
      "string 1: opening jambs in order (a mirrored door swaps L/R)")
check(s2 is not None and s2.refs == [("wall", 13, "core_ext"), ("open", 21, "C"), ("open", 22, "C"), ("wall", 14, "core_ext")],
      "string 2: corner core faces and opening centers")
check(s3 is not None and s3.refs == [("wall", 13, "core_ext"), ("wall", 14, "core_ext")], "string 3: overall corner to corner")
check(abs(s1.a[1] - (40.5 + 4)) < 1e-6 and abs(s2.a[1] - (40.5 + 7)) < 1e-6 and abs(s3.a[1] - (40.5 + 10)) < 1e-6,
      "strings stacked out from the finish face: 1/2\" then 3/8\" apart")
check(near(sorted([s3.a[0], s3.b[0]]), [-0.2, 60.2]), "overall spans the core faces")
bottom = [d for d in ext if abs(d.a[1] - d.b[1]) < 1e-9 and d.a[1] < 0]
check(sorted(d.rule_key for d in bottom) == ["arch_ext_edges"], "bottom with no openings: string 2 only (it is the overall)")
check(abs(outline[PL.okey((0, 1))] - 40.5) < 1e-9 and abs(outline[PL.okey((0, -1))] - 0.5) < 1e-9, "outline per side")

ext_s, _ = PL.exterior(W, OPS, R.SMALL, ranks, 384, R.paper_to_model, first, gap, R.SMALL)
check(not [d for d in ext_s if d.rule_key == "arch_ext_openings"]
      and not [d for d in ext_s if any(r[0] == "open" for r in d.refs)], "small scale: no openings at all")

# grids outside the overall, and grids pushed out to make room
GV = [PL.GridLine(31, (0, -5), (0, 45), False, True), PL.GridLine(32, (30, -5), (30, 45), False, True),
      PL.GridLine(33, (60, -5), (60, 45), False, True)]
gf = PL.families(GV, 1.0 / 256.0)
gch = PL.grid_chain(gf, arch.rule("grid_chain"), 96, R.paper_to_model, outline, first, gap)
gov = PL.grid_overall(gf, arch.rule("grid_overall"), 96, R.paper_to_model, outline, first, gap)
check(abs(gch[0].a[1] - (40.5 + 4 + 3 * 3)) < 1e-6 and abs(gov[0].a[1] - (40.5 + 4 + 4 * 3)) < 1e-6,
      "grid chain is string 4, grid overall string 5, outside the building overall")
room = PL.grid_room(gch + gov, R.paper_to_model(0.25, 96))
check(sorted(room) == [31, 32, 33] and abs(room[31][1] - (40.5 + 16 + 2)) < 1e-6 and room[31][0] == "max",
      "grid ends move out past the outermost string")

# --- exterior: nearest side, reach, witness lines that cross walls ------------------------------------------
# 60x40 box with a 10 ft bump-out at the bottom (x 20..30, 6 ft deep) and a 10 ft notch in the top (x 20..30,
# 10 ft deep). At 1/8" the reach is 1" = 8 ft.
def fw(i, a, b, o, outer):
    return PL.FWall(i, a, b, o, outer - 0.3, outer, 1.0)
WB = [fw(11, (0, 40), (20, 40), (0, 1), 40.5), fw(19, (30, 40), (60, 40), (0, 1), 40.5),
      fw(22, (20, 30), (30, 30), (0, 1), 30.5),                                  # notch bottom, 10 ft back
      fw(20, (20, 30), (20, 40), (1, 0), 20.5), fw(21, (30, 30), (30, 40), (-1, 0), -29.5),   # notch sides
      fw(12, (0, 0), (20, 0), (0, -1), 0.5), fw(15, (30, 0), (60, 0), (0, -1), 0.5),
      fw(16, (20, -6), (30, -6), (0, -1), 6.5),                                  # bump-out face
      fw(17, (20, -6), (20, 0), (-1, 0), -19.5), fw(18, (30, -6), (30, 0), (1, 0), 30.5),     # bump-out flanks
      fw(13, (0, 0), (0, 40), (-1, 0), 0.5), fw(14, (60, 0), (60, 40), (1, 0), 60.5)]
OB = [PL.Opening(41, 18, (30, -3), 3.0, bx=(0, 1)),     # window in the bump-out's east flank
      PL.Opening(42, 22, (25, 30), 3.0),                 # door at the bottom of the notch
      PL.Opening(43, 20, (20, 35), 3.0, bx=(0, 1)),      # window in the notch's west side (faces east)
      PL.Opening(44, 14, (60, 20), 3.0, bx=(0, 1))]      # window in the main east wall
eb, _ = PL.exterior(WB, OB, R.PLAN, ranks, 96, R.paper_to_model, first, gap, R.SMALL,
                    reach_ft=R.paper_to_model(1.0, 96))
def ids(d):
    return set(r[1] for r in d.refs)
east_main = [d for d in eb if d.out == (1, 0) and not d.local]
check(east_main and all(41 not in ids(d) and 43 not in ids(d) for d in east_main),
      "a bump-out flank 30 ft back is not thrown onto the main east string")
loc41 = [d for d in eb if d.local and 41 in ids(d)]
check(loc41 and all(abs(d.a[0] - (30.5 + (4 if d.rule_key == "arch_ext_openings" else 7))) < 1e-6 for d in loc41),
      "its window gets short strings just outside the flank")
loc42 = [d for d in eb if d.local and 42 in ids(d)]
check(loc42 and all(30.5 < d.a[1] < 40 for d in loc42) and
      [d for d in loc42 if d.rule_key == "arch_ext_edges"][0].refs[0] == ("wall", 20, "core_ext"),
      "the notch-bottom door is located inside the notch, from the notch side")
loc43 = [d for d in eb if 43 in ids(d)]
check(loc43 and all(d.local and 20.5 < d.a[0] < 29.5 for d in loc43),
      "a window facing into the notch is dimensioned inside the notch, its witness lines stop short of the far side")
north_main = [d for d in eb if d.out == (0, 1) and not d.local]
check(north_main and all(42 not in ids(d) for d in north_main), "the notch door is not on the main north string")
south = [d for d in eb if d.out == (0, -1)]
s2s = [d for d in south if d.rule_key == "arch_ext_edges"]
check(len(s2s) == 1 and not s2s[0].local and abs(s2s[0].a[1] + 6.5 + 7) < 1e-6,
      "a 6 ft bump-out is within reach: one south string outside it")
ov_n = [d for d in eb if d.out == (0, 1) and d.rule_key == "arch_ext_overall"]
check(ov_n and ov_n[0].refs == [("wall", 13, "core_ext"), ("wall", 14, "core_ext")], "north overall corner to corner")
depth_strings = [d for d in eb if d.local and d.corner_only]
check(not [d for d in depth_strings if ids(d) == set([19, 22])]
      and not [d for d in eb if d.local and ids(d) == set([12, 16])] and [d for d in eb if d.local and 41 in ids(d)],
      "the notch depth and the bump-out depth are each measured once (on the side with the opening)")
check(PL.visible(WB, (0, 1), (1, 0), 25, 30.5) is True and PL.visible(WB, (1, 0), (0, 1), 35, 20.5) is False and
      PL.visible(WB, (1, 0), (0, 1), 35, 20.5, upto=28) is True,
      "witness lines: clear out of the notch's mouth, blocked across it, clear up to a short string")

# --- title block fit ------------------------------------------------------------
allr = ext + gch + gov
roomy = ((-100, -100), (200, 200))
check(PL.fit_factor(outline, allr, roomy, 6.0) == (1.0, []), "plenty of room: spacing untouched")
tight = ((-100, -100), (200, 40.5 + 10))     # top edge 10 ft past the finish face
k, sides = PL.fit_factor(outline, allr, tight, 2.0)
check(sides == [PL.okey((0, 1))] and abs(k - (10 - 2) / 16.0) < 1e-9, "top too tight: spacing scaled to fit")
ext_k, outline_k = PL.exterior(W, OPS, R.PLAN, ranks, 96, R.paper_to_model, first * k, gap * k, R.SMALL)
gk = (PL.grid_chain(gf, arch.rule("grid_chain"), 96, R.paper_to_model, outline_k, first * k, gap * k)
      + PL.grid_overall(gf, arch.rule("grid_overall"), 96, R.paper_to_model, outline_k, first * k, gap * k))
check(abs(max(d.a[1] for d in gk) - (40.5 + 8)) < 1e-6, "after scaling the outermost string sits on the limit less bubble room")
check(PL.outside(tight, ext_k + gk) == [], "nothing past the title block after fitting")
check(len(PL.outside(((-100, -100), (200, 45)), ext_k + gk)) > 0, "strings past the edge are reported")

# --- clearing the path ------------------------------------------------------------
s1k = [d for d in ext if d.rule_key == "arch_ext_openings"][0]          # y = 44.5, x 13.5 .. 41.5
half = R.paper_to_model(0.15625, 96)
bands = [PL.band(d, half, 1.0) for d in ext if abs(d.a[1] - d.b[1]) < 1e-9 and d.a[1] > 40]
tag = PL.Box(901, (20, 44.0), (24, 45.6))            # sits on string 1
far = PL.Box(902, (20, 60), (24, 61))                # clear of everything
mv, stuck = PL.clear_path([tag, far], bands, R.paper_to_model(0.0625, 96))
check(902 not in mv and stuck == [], "a tag out of the way is left alone")
dy = mv.get(901, (0, 0))[1]
moved = PL.Box(901, (20, 44.0 + dy), (24, 45.6 + dy))
check(901 in mv and abs(mv[901][0]) < 1e-9 and not [b for b in bands if PL._hits(moved, b)],
      "a tag on a string moves across it, clear of every string")
check(dy > 0 and 45.6 + dy > 40.5 + 10 + 1.25, "it goes outward, past every string, not onto the wall")
mv3, _ = PL.clear_path([tag], bands, R.paper_to_model(0.0625, 96), limit=((-100, -100), (200, 47)))
check(mv3[901][1] < 0, "when outward would leave the title block it falls back the other way")
tag2 = PL.Box(904, (21, 44.2), (23, 45.0))          # a second tag on the same string, same spot
mv4, _ = PL.clear_path([tag, tag2], bands, R.paper_to_model(0.0625, 96))
b1 = (tag.lo[1] + mv4[901][1], tag.hi[1] + mv4[901][1])
b2 = (tag2.lo[1] + mv4[904][1], tag2.hi[1] + mv4[904][1])
check(b2[0] >= b1[1] or b2[1] <= b1[0], "two tags moved out of a string don't land on each other")
inner = [PL.band(d, half, 1.0) for d in PL.to_grid(gf, [PL.Item(500, (34, 20))], R.RULESETS[R.STRUCT].rule("str_columns"),
                                                   96, R.paper_to_model, 0.125)[0]]
check(all(b[7] is None for b in inner), "element-to-grid strings have no outward side (shortest move)")
big = PL.Box(903, (20, 43), (24, 56))                # taller than the whole stack
mv2, stuck2 = PL.clear_path([big], bands, R.paper_to_model(0.0625, 96))
check(903 in mv2 and not [b for b in bands if PL._hits(PL.Box(9, (20, 43 + mv2[903][1]), (24, 56 + mv2[903][1])), b)],
      "a big tag steps over all the stacked strings one way, no bouncing")

# --- interior strings: same 60x40 box, partitions at x=20 (full height), x=40 (bottom half), y=20 (x 20..60) --
def pw(i, p0, p1, o, loc, ext=False, fin=0.05, core=0.2, half=0.25, **kw):
    """Wall on location `loc` (position along o): finish faces +-half, core faces +-core (ext side) /
    -(half - fin) (int side)."""
    faces = {"ext": loc + half, "int": loc - half, "core_ext": loc + core, "core_int": loc - (half - fin)}
    return PL.PWall(i, p0, p1, o, faces, 2 * half, exterior=ext, **kw)


PW = [pw(11, (0, 40), (60, 40), (0, 1), 40, True, half=0.5),
      pw(12, (0, 0), (60, 0), (0, -1), 0, True, half=0.5),
      pw(13, (0, 0), (0, 40), (-1, 0), 0, True, half=0.5),
      pw(14, (60, 0), (60, 40), (1, 0), 60, True, half=0.5),
      pw(31, (20, 0), (20, 40), (1, 0), 20),
      pw(32, (40, 0), (40, 20), (-1, 0), -40),     # flipped: exterior side faces -x
      pw(33, (20, 20), (60, 20), (0, 1), 20)]
ins = PL.interior(PW, "arch_interior")
vx = [d for d in ins if abs(d.a[1] - d.b[1]) < 1e-9]
hy = [d for d in ins if abs(d.a[0] - d.b[0]) < 1e-9]
check(len(vx) == 1 and len(hy) == 1, "one string per direction locates every partition")
check(vx and vx[0].refs[0] == ("wall", 13, "core_ext") and hy and hy[0].refs[0] == ("wall", 12, "core_ext"),
      "strings start at the bottom-left building corner (core exterior face)")
check(vx and [r[1] for r in vx[0].refs] == [13, 31, 32] and abs(vx[0].a[1] - 10) < 1e-9,
      "x string crosses both vertical partitions, midway between the walls it runs along")
check(vx and vx[0].refs[1][2] == "core_int" and vx[0].refs[2][2] == "core_ext",
      "each partition to the core face looking toward the datum (flipped wall too)")
check(vx and near(sorted([vx[0].a[0], vx[0].b[0]]), [-0.2, 39.8]), "x string spans corner core to last stud face")
check(PL.interior(PW + [pw(34, (50, 0), (50, 10), (1, 0), 50)], "k") and
      sum(len(d.refs) - 1 for d in PL.interior(PW + [pw(34, (50, 0), (50, 10), (1, 0), 50)], "k")
          if abs(d.a[1] - d.b[1]) < 1e-9) == 3, "a short partition joins the string that crosses it")
cb = PL.interior(PW + [pw(35, (45, 30), (45, 38), (1, 0), 45)], "k")
xs = [d for d in cb if abs(d.a[1] - d.b[1]) < 1e-9]
check(len(xs) == 2 and all(d.refs[0] == ("wall", 13, "core_ext") for d in xs) and
      sum(len(d.refs) - 1 for d in xs) == 3, "a partition the first string misses gets a second string, from the datum")
ali = PL.interior(PW + [pw(36, (20, 42), (20, 50), (1, 0), 20)], "k")
check(sum(1 for d in ali if abs(d.a[1] - d.b[1]) < 1e-9) == 1, "a wall in line with one located is not dimensioned again")
# a bump-out at the bottom (x 20..30, 6 ft deep): the string to partition 33 (at x 48) must start at the south wall it
# meets there, not at the bump-out's face 6 ft lower in open air
PB = [pw(11, (0, 40), (60, 40), (0, 1), 40, True, half=0.5),
      pw(41, (0, 0), (20, 0), (0, -1), 0, True, half=0.5), pw(42, (30, 0), (60, 0), (0, -1), 0, True, half=0.5),
      pw(43, (20, -6), (30, -6), (0, -1), 6, True, half=0.5),
      pw(44, (20, -6), (20, 0), (-1, 0), -20, True, half=0.5), pw(45, (30, -6), (30, 0), (1, 0), 30, True, half=0.5),
      pw(13, (0, 0), (0, 40), (-1, 0), 0, True, half=0.5), pw(14, (60, 0), (60, 40), (1, 0), 60, True, half=0.5),
      pw(33, (40, 20), (60, 20), (0, 1), 20)]
bi = [d for d in PL.interior(PB, "k") if abs(d.a[0] - d.b[0]) < 1e-9]
check(len(bi) == 1 and bi[0].refs[0] == ("wall", 42, "core_ext") and min(bi[0].a[1], bi[0].b[1]) > -1,
      "a partition string starts at the exterior wall it meets (nearest datum), not out past a bump-out")
PB2 = PB + [pw(34, (22, -4), (28, -4), (0, 1), -4)]    # a partition inside the bump-out
bi2 = [d for d in PL.interior(PB2, "k") if abs(d.a[0] - d.b[0]) < 1e-9]
check(any(d.refs[0] == ("wall", 43, "core_ext") and ("wall", 34, "core_int") in d.refs for d in bi2),
      "a partition inside the bump-out still measures from the bump-out's own face")
nog = PL.interior([w for w in PW if not w.exterior], "k", fams=gf)
check(nog and all(d.refs[0][0] == "grid" for d in nog), "no exterior walls: strings start at the nearest grid")
cut = PL.interior(PW, "k", bounds=((-5, -5), (65, 8)))
check(all(-5 < d.a[1] < 8 for d in cut if abs(d.a[1] - d.b[1]) < 1e-9), "strings stay inside the crop")
st = PL.interior(PW, "k", structural_only=True)
check(st == [], "structural only: partitions not marked structural are left out")

# callout: datum wall marked ODI Dim Datum
cw = [pw(41, (0, 0), (0, 12), (-1, 0), 0, datum=True), pw(42, (5, 0), (5, 12), (1, 0), 5),
      pw(43, (9, 0), (9, 12), (1, 0), 9), pw(44, (12, 0), (12, 12), (1, 0), 12, datum=False)]
co = PL.interior(cw, "arch_callout", mode="callout")
check(co and co[0].refs[0] == ("wall", 41, "core_int") and [r[1] for r in co[0].refs] == [41, 42, 43, 44],
      "callout: from the side of the datum wall facing the room, every wall once")
cw2 = [pw(41, (0, 0), (0, 12), (-1, 0), 0), pw(42, (5, 0), (5, 6), (1, 0), 5), pw(44, (12, 0), (12, 12), (1, 0), 12)]
co2 = PL.interior(cw2, "arch_callout", mode="callout")
check(co2 and co2[0].refs[0][1] in (41, 44), "callout without a marked wall: the longest wall is the datum")

# CLEAR: room between x=20..40, y=0..20; and a narrow corridor
room = PL.RoomInfo(1, (30, 10), [(31, (20.25, 0.5), (20.25, 19.75)), (32, (39.75, 0.5), (39.75, 19.75)),
                                 (12, (20.25, 0.5), (39.75, 0.5)), (33, (20.25, 19.75), (39.75, 19.75))],
                   u"TOILET", True)
cl = PL.clear_dims([room], PW, "arch_interior", u"CLEAR")
check(len(cl) == 2 and all(d.note == u"CLEAR" for d in cl), "a clearance room gets CLEAR both ways")
cx = [d for d in cl if abs(d.a[1] - d.b[1]) < 1e-9]
check(cx and cx[0].refs == [("wall", 31, "ext"), ("wall", 32, "ext")] and near(sorted([cx[0].a[0], cx[0].b[0]]), [20.25, 39.75]),
      "CLEAR measures finish face to finish face, the faces looking into the room")
cor = PL.RoomInfo(2, (22, 10), [(31, (20.25, 0.5), (20.25, 19.75)), (37, (23.75, 0.5), (23.75, 19.75)),
                                (12, (20.25, 0.5), (23.75, 0.5)), (33, (20.25, 19.75), (23.75, 19.75))],
                  u"CORRIDOR", True)
cc = PL.clear_dims([cor], PW + [pw(37, (24, 0), (24, 20), (1, 0), 24)], "k", u"CLEAR")
check(len(cc) == 1 and abs(cc[0].a[1] - cc[0].b[1]) < 1e-9, "a corridor gets only its clear width")
check(PL.clear_dims([PL.RoomInfo(3, (30, 10), room.segs, u"OFFICE", False)], PW, "k", u"CLEAR") == [],
      "other rooms get no CLEAR dimension")
off = PL.clear_dims([room], PW, "k", u"CLEAR", offset_ft=2.0)
check(any(abs(d.a[1] - 12.0) < 1e-9 for d in off), "the CLEAR line steps off the room point so the room tag keeps its spot")
check(R.RULESETS[R.ARCH].rule("arch_interior").built and R.RULESETS[R.ARCH].rule("arch_callout").built,
      "interior and callout rules are built")

from odishared import params as P  # noqa: E402
check((R.VIEW_PARAM, R.ROOM_CLEAR_PARAM, R.WALL_DATUM_PARAM) == (P.DIM_RULES, P.DIM_CLEAR, P.DIM_DATUM)
      and all(n in P.DEFS for n in (P.DIM_RULES, P.DIM_CLEAR, P.DIM_DATUM)),
      "the rule parameters are ODI shared parameters with fixed GUIDs")
check(len(set(v[1] for v in P.DEFS.values())) == len(P.DEFS), "ODI shared parameter GUIDs are unique")

# --- coverage -------------------------------------------------------------------------------------------
from autodim import coverage as CV  # noqa: E402
reqs = R.requirements(R.PLUMB, R.PLAN, R.FLOOR)
check([r.key for r in reqs] == ["floor_sink", "floor_drain", "cleanout", "grease_int", "water_heater", "fixtures"],
      "plumbing floor plan: its requirements table")
check([r.key for r in R.requirements(R.PLUMB, R.PLAN, R.ROOF)] == ["roof_drain", "vtr"], "plumbing roof plan")
fs = reqs[0]
check(fs.matches("OST_PlumbingFixtures", u"floor_sink", u"") and fs.matches("OST_PlumbingFixtures", u"", u"ODI - CK Floor Sink 12x12")
      and not fs.matches("OST_PlumbingFixtures", u"hand_sink", u"Hand Sink") and not fs.matches("OST_Doors", u"floor_sink"),
      "a floor sink is found by ODI Item Key or by name, in its categories")
check(reqs[-1].matches("OST_PlumbingFixtures", u"hand_sink", u"Hand Sink"), "a row with no keys or words takes the rest")
GC = [PL.GridLine(1, (0, -5), (0, 45), name=u"1"), PL.GridLine(2, (30, -5), (30, 45), name=u"2"),
      PL.GridLine(3, (-5, 0), (65, 0), name=u"A"), PL.GridLine(4, (-5, 20), (65, 20), name=u"B")]
a1 = CV.CItem(101, "floor_sink", (12, 7), [(1, 0), (0, 1)])       # dimensioned both ways
a2 = CV.CItem(102, "floor_sink", (17, 11), [(1, 0), (0, 1)])      # E-W only
a3 = CV.CItem(103, "floor_sink", (30, 20), [(1, 0), (0, 1)])      # on grids 2 and B
a4 = CV.CItem(104, "floor_sink", (44, 9), [(1, 0), (0, 1)])       # nothing
a5 = CV.CItem(105, "floor_drain", (50, 30), [(1, 0), (0, 1)])     # in an enlarged view
DM = [CV.DimRec([1, 101], (1, 0)), CV.DimRec([101, 3], (0, -1)), CV.DimRec([1, 102, 999], (1, 0))]
OT = [CV.DimRec([105, 2], (1, 0), u"A-501", ((40, 25), (60, 40))), CV.DimRec([105, 4], (0, 1), u"A-501", ((40, 25), (60, 40))),
      CV.DimRec([104, 2], (1, 0), u"A-502", ((0, 30), (10, 40)))]
res = CV.check([a1, a2, a3, a4, a5], DM, GC, OT)
st = dict((r.item.id, r.status) for r in res)
check(st == {101: "covered", 102: "partial", 103: "covered", 104: "missing", 105: "covered"},
      "covered / partial / missing per item")
r2 = [r for r in res if r.item.id == 102][0]
check(len(r2.missing) == 1 and CV.direction_name(r2.missing[0]) == u"N-S", "a partial item names the direction still missing")
check([r for r in res if r.item.id == 103][0].by == [("grid", u"2"), ("grid", u"B")], "an item on two grids needs no dimension")
check([r for r in res if r.item.id == 105][0].by[0] == ("view", u"A-501", None, None), "covered in the enlarged view that shows it")
# a furniture / equipment plan locates items, not walls or doors
fw = CV.CItem(106, "partitions", (50, 30), [(1, 0)])
fw.kind = "wall"
fi = CV.CItem(107, "floor_sink", (50, 30), [(1, 0)])
FP = [CV.DimRec([106, 107], (1, 0), u"FURN (A-112)", ((40, 25), (60, 40)), 9, 99, "furniture")]
rf = dict((r.item.id, r) for r in CV.check([fw, fi], [], [], FP))
check(rf[106].status == "missing" and rf[107].by[0] == ("view", u"FURN (A-112)", 9, 99),
      "a furniture plan's dimension locates a fixture, not a wall")
# the window's rows: where it is located, and this view alone
from autodim import scene as SC
snap_c = {"cov": {"items": [fi], "dims": [], "datums": [], "others": FP, "tol": 0.01, "pts": {107: (50, 30)}, "r": 1.0},
          "planned": [], "alternates": []}
rows_c, now_c, _ = SC.coverage(snap_c)
check(rows_c[0]["where"] == [(u"FURN (A-112)", 9, [99])] and now_c.get("elsewhere") == 1 and u"A-112" in rows_c[0]["text"],
      "a row says which view locates it")
rows_c, now_c, _ = SC.coverage(snap_c, others=False)
check(rows_c[0]["status"] == "missing" and not rows_c[0]["where"], "Count other views off: this view alone")
check([r for r in res if r.item.id == 104][0].by == [None, None], "an enlarged view that doesn't show the item doesn't count")
edge = CV.CItem(106, "grease_int", (30, 20), [(1, 0), (0, 1)], measure="edge")
check(CV.check([edge], [], GC)[0].status == "missing", "an edge item on a grid line is not located by the grid")
wl = CV.CItem(107, "partitions", (20, 10), [(1, 0)])
check(CV.check([wl], [CV.DimRec([13, 107, 31], (1, 0))])[0].status == "covered" and
      CV.check([wl], [CV.DimRec([107, 12], (0, 1))])[0].status == "missing", "a partition needs a dimension across it")
sm = CV.summary(res, reqs)
check([(r.key, c, p, m) for r, c, p, m in sm] == [("floor_sink", 2, 1, 1), ("floor_drain", 1, 0, 0)], "summary per row")
sg, none = CV.suggest(res, PL.families(GC, 1.0 / 256.0), R.RULESETS[R.PLUMB].rule("plb_fixtures"), 48, R.paper_to_model, 0.125)
check(sorted((d.refs[0][1] if d.refs[0][0] == "item" else d.refs[1][1]) for d in sg) == [102, 104, 104] and not none,
      "suggestions only for what is missing: 102 N-S, 104 both ways")
check(all(abs(d.a[0] - d.b[0]) < 1e-9 for d in sg if 102 in [r[1] for r in d.refs]), "102 gets only its N-S dimension")

# --- discipline of shared / crossing categories ---------------------------------------------------------
check(R.element_discipline("OST_GenericModel") == (None, None), "a generic model says nothing about its discipline")
check(R.element_discipline("OST_GenericModel", u"", u"", u"floor_sink") == (R.PLUMB, "key"), "its ODI Item Key does")
check(R.element_discipline("OST_GenericModel", u"", u"Plumbing") == (R.PLUMB, "family"), "so does its family")
check(R.element_discipline("OST_MechanicalEquipment", u"Plumbing", u"Mechanical") == (R.PLUMB, "marked"),
      "the element's own ODI Discipline wins over the family and the category")
pr = dict((r.key, r) for r in R.REQUIREMENTS[R.PLUMB])
mr = dict((r.key, r) for r in R.REQUIREMENTS[R.MECH])
wh = ("OST_MechanicalEquipment", u"", u"ODI - CK Tankless Water Heater Standard")
check(pr["water_heater"].matches(*wh, disc=R.MECH, firm=False) and mr["mech_equipment"].matches(*wh, disc=R.MECH, firm=False),
      "a water heater in Mechanical Equipment shows on plumbing plans by its name, and on mechanical until marked")
check(pr["water_heater"].matches(*wh, disc=R.PLUMB, firm=True) and not mr["mech_equipment"].matches(*wh, disc=R.PLUMB, firm=True),
      "marked Plumbing: plumbing plans only")
gm = ("OST_GenericModel", u"", u"Custom Floor Sink")
check(not pr["floor_sink"].matches(*gm) and pr["floor_sink"].matches(*gm, disc=R.PLUMB, firm=True),
      "a generic model 'floor sink' counts only once its discipline is known")
check(R.guess_discipline(gm[0], gm[2]) == (R.PLUMB, pr["floor_sink"]), "and its name suggests Plumbing when asking")
check(not mr["mech_equipment"].matches(*gm, disc=R.PLUMB, firm=True), "a plumbing item is not mechanical equipment")
check(R.view_kind(False, u"North", u"", R.ELEVATION) == R.ELEVATION and
      [r.key for r in R.requirements(R.ARCH, R.PLAN, R.ELEVATION)] == ["elev_openings", "accessory_heights"] and
      [r.key for r in R.requirements(R.PLUMB, R.ENLARGED, R.SECTION)] == ["fixture_heights"],
      "elevations and sections have their own rows")

# --- equipment edges ------------------------------------------------------------------------------------
er = R.RULESETS[R.MECH].rule("mech_equipment")
check(er.built and er.kind == "to_edge", "equipment edge rule is built")
ef = PL.families(GC, 1.0 / 256.0)          # grids 1 (x=0), 2 (x=30), A (y=0), B (y=20)
# a 6 x 3 unit centered at (36, 9): x edges 33 / 39, y edges 7.5 / 10.5
unit_ = PL.EItem(301, (36, 9), (1, 0), (0, 1), {"x": [(33, "L"), (39, "R")], "y": [(7.5, "F"), (10.5, "B")]})
ed, rot, ong, noe = PL.to_edge(ef, [unit_], er, 48, R.paper_to_model, 0.125)
ex = [d for d in ed if abs(d.a[1] - d.b[1]) < 1e-9]
ey = [d for d in ed if abs(d.a[0] - d.b[0]) < 1e-9]
check(len(ex) == 1 and ex[0].refs == [("grid", 2), ("edge", 301, "L")] and near(sorted([ex[0].a[0], ex[0].b[0]]), [30, 33]),
      "E-W: grid 2 to the near (left) edge, 3 ft")
check(len(ey) == 1 and ey[0].refs == [("grid", 3), ("edge", 301, "F")] and near(sorted([ey[0].a[1], ey[0].b[1]]), [0, 7.5]),
      "N-S: the bottom edge to grid A (7'-6\", nearer than the top edge to B)")
check(ex and ex[0].a[1] > 10.5 and ey and ey[0].a[0] > 39, "edge strings run just past the unit, clear of it")
turned = PL.EItem(302, (36, 9), (0, 1), (-1, 0), {"x": [(7.5, "L"), (10.5, "R")], "y": [(-39, "F"), (-33, "B")]})
td = PL.to_edge(ef, [turned], er, 48, R.paper_to_model, 0.125)[0]
check(sorted(r[2] for d in td for r in d.refs if r[0] == "edge") == ["B", "L"],
      "a unit turned 90 degrees uses its own axes: its Back edge E-W, its Left edge N-S")
check(near(sorted(PL.dot(p, (1, 0)) for d in td if abs(d.a[1] - d.b[1]) < 1e-9 for p in (d.a, d.b)), [30, 33]),
      "and still measures 3 ft from grid 2")
ongrid = PL.EItem(303, (32, 9), (1, 0), (0, 1), {"x": [(30, "L"), (34, "R")], "y": [(7.5, "F"), (10.5, "B")]})
d3, _, og3, _ = PL.to_edge(ef, [ongrid], er, 48, R.paper_to_model, 0.125)
check(og3 == [303] and all(abs(d.a[1] - d.b[1]) > 1e-9 for d in d3), "an edge on a grid needs no dimension that way")
noedge = PL.EItem(304, (36, 9), (1, 0), (0, 1), {"y": [(7.5, "F"), (10.5, "B")]})
d4, _, _, ne4 = PL.to_edge(ef, [noedge], er, 48, R.paper_to_model, 0.125)
check(ne4 == [304] and len(d4) == 1, "no edge references one way: that way is reported, the other is made")
only = PL.to_edge(ef, [unit_], er, 48, R.paper_to_model, 0.125, only={301: [(0, 1)]})[0]
check(len(only) == 1 and abs(only[0].a[0] - only[0].b[0]) < 1e-9, "Dimension Check: only the direction missing")
eci = CV.CItem(301, "mech_equipment", (32, 9), [(1, 0), (0, 1)], measure="edge", edges=[(30.01, 34), (7.5, 10.5)])
check(CV.check([eci], [], GC)[0].by[0] == ("grid", u"2") and CV.check([eci], [], GC)[0].by[1] is None,
      "coverage: equipment with an edge on a grid is located that way")
sg2, none2 = CV.suggest(CV.check([CV.CItem(301, "mech_equipment", (36, 9), [(1, 0), (0, 1)], measure="edge",
                                           edges=[(33, 39), (7.5, 10.5)])], [], GC),
                        ef, er, 48, R.paper_to_model, 0.125, {301: unit_})
check(len(sg2) == 2 and not none2, "coverage suggests the edge dimensions for missing equipment")

# --- assistant window scene -------------------------------------------------------------------------------
from autodim import scene as SC
check(SC.ft_in(12.5417) == u"12'-6 1/2\"" and SC.ft_in(10.0) == u"10'-0\"", "feet-inches for string values")
sd = PL.Dim("arch_ext_edges", [], (0, -3), (10, -3))
sd.u, sd.at_u = (1, 0), [0, 4, 10]
check(SC.ticks(sd) == [(0, -3), (4, -3), (10, -3)], "a planned string's ticks at its references")
snap_ = {"walls": [{"id": 1, "poly": [(0, 0), (10, 0), (10, 1), (0, 1)], "exterior": True, "structural": False,
                    "type": "W"}],
         "rooms": [{"id": 5, "name": "Corridor 101", "pt": (5, 5), "loops": [[(0, 0), (10, 0), (10, 10)]],
                    "clear": True, "flagged": False}],
         "grids": [{"id": 3, "name": "A", "p0": (0, -5), "p1": (0, 15), "b0": True, "b1": False}],
         "planned": [{"id": "x|a", "rule": "arch_ext_edges", "kind": "exterior", "ticks": SC.ticks(sd)}],
         "coverage": [{"id": 9, "pt": (2, 2), "status": "missing", "label": "Floor sink", "text": "needs both"}],
         "existing": [], "limit": ((-20, -20), (30, 30))}
lay = SC.build(snap_, skip={"x|a"})
check([p.style for p in lay["base"] if p.kind == "poly"] == ["circ", "wall_ext"], "circulation tinted, exterior wall heavy")
check(lay["plan"][0].style == "skip" and lay["plan"][0].text == u"4'-0\" | 6'-0\"", "a left-out string is drawn faint, with its values")
check(lay["purpose"][0].style == "bad" and lay["purpose"][0].key == ("item", 9), "a missing item is red and clickable")
check(sum(1 for p in lay["emphasis"] if p.kind == "circle") == 1, "a bubble only where the grid shows one")

# --- locate-everything engine (lean.py) ---------------------------------------------------------------------
from autodim import lean as LN
LG = [PL.GridLine(31, (0, -5), (0, 45), name="1"), PL.GridLine(32, (30, -5), (30, 45), name="2"),
      PL.GridLine(33, (60, -5), (60, 45), name="3"), PL.GridLine(34, (-5, 0), (65, 0), name="A"),
      PL.GridLine(35, (-5, 40), (65, 40), name="B")]
LO = [PL.Opening(51, 31, (20, 30), 3.0, bx=(0, 1)), PL.Opening(52, 33, (50, 20), 3.0)]
LI = [LN.LeanItem(61, (50, 30), (1, 0), (0, 1), "item", "plumb_fixtures", "Lavatory"),
      LN.LeanItem(62, (30, 10), (1, 0), (0, 1), "column", "str_cols", "Column")]
res = {}
for th in LN.THEMES:
    res[th.key] = LN.plan(PW, LG, LO, LI, th, 96, R.paper_to_model)
    m = res[th.key]["metrics"]
    check(m["located"] == m["targets"] and not res[th.key]["unlocated"], th.label + ": every target located")


def _count(dims, key):
    return sum(1 for d in dims for r in d.refs if (r[0], r[1]) == key)
lean_d = res["lean"]["dims"]
check(all(_count(lean_d, k) == 1 for k in (("wall", 31), ("wall", 32), ("wall", 33), ("open", 51), ("open", 52))) and
      _count(lean_d, ("item", 61)) == 2 and _count(lean_d, ("item", 62)) == 1,
      "Lean: each wall and door once, the lavatory once each way, the column only N-S (it is on grid 2)")
check(res["lean"]["metrics"]["lanes"] < res["lean"]["metrics"]["strings"], "Lean: strings share lanes")
lay = res["layout"]["dims"]
check(all(any(r[0] == "grid" or r[1] in (11, 12, 13, 14) for r in d.refs) for d in lay),
      "Layout: every string hangs from a grid or the exterior, never only from partitions")
check(("open", 51, "R") in [r for d in lay for r in d.refs] or ("open", 51, "L") in [r for d in lay for r in d.refs],
      "Layout: doors by jamb")
check(not [d for d in res["schematic"]["dims"] if any(r[0] in ("open",) or r[1] == 61 for r in d.refs)],
      "Schematic: no doors or fixtures")
enl = res["enlarged"]["dims"]
check(any(("open", 51, "L") in d.refs and any(r[0] == "wall" for r in d.refs) for d in enl),
      "Enlarged: the door is measured from the wall face, not a grid")
alts_ = res["lean"]["alternates"]
check(alts_ and not set(tuple(x.refs) for x in alts_) & set(tuple(d.refs) for d in lean_d) and
      all(getattr(x, "alternate", False) for x in alts_), "alternatives offered, none a copy of a chosen string")
check(all(abs(d.a[0] - d.b[0]) < 1e-9 or abs(d.a[1] - d.b[1]) < 1e-9 for d in lean_d), "strings run square")
# typical doors (decided 2026-12-11): 4" from the adjacent wall's finish face (or 6" past a 2" frame) get no string;
# the plan returns the note. Door 71 in wall 31: its upper jamb 4" below wall 11's inside face (39.5); door 72 in
# wall 33: its left jamb 6" right of wall 32's face (40.25); door 73 in wall 33 is 2'-0" off wall 32: located.
TD = [PL.Opening(71, 31, (20, 39.5 - 4 / 12.0 - 1.5), 3.0, bx=(0, 1)),
      PL.Opening(72, 33, (40.25 + 0.5 + 1.5, 20), 3.0), PL.Opening(73, 33, (40.25 + 2.0 + 1.5 + 8, 20), 3.0)]
td = LN.plan(PW, LG, TD, [], "lean", 96, R.paper_to_model)
check(td["typical_doors"] == [71, 72] and td["door_note"] == u'DOORS 4" FROM ADJACENT WALL U.N.O.' and
      not [r for d in td["dims"] for r in d.refs if r[0] == "open" and r[1] in (71, 72)] and
      [r for d in td["dims"] for r in d.refs if r[0] == "open" and r[1] == 73],
      "doors 4\" off the adjacent wall: no strings, one note; a door 2'-0\" off is still located")
check(any(r[0] == LN.WHY_TYP_DOOR and r[1] == 2 for r in td["left_out"]), "typical doors are reported as left to the note")
td0 = LN.plan(PW, LG, TD, [], "lean", 96, R.paper_to_model, typ_door=False)
check(not td0["typical_doors"] and not td0["door_note"], "typical-door note off: every door located")
pmw = [pw(81, (0, 0), (0, 10), (-1, 0), 0), pw(82, (5, 0), (5, 10), (1, 0), 5), pw(83, (9, 0), (9, 10), (1, 0), 9)]
pmw[0].phase = "existing"
pmd = PL.Dim("k", [("wall", 81, "int"), ("wall", 82, "ext"), ("wall", 83, "ext")], (0, 1), (9, 1))
PL.mark_existing([pmd], pmw)
check(pmd.pm == set([0]), "+/- only on the segment that ends on the existing wall (no VIF)")
# arch roof plans (decided 2026-12-11): a 60 x 40 roof edge outside to outside; a 6 x 4 cricket at x 10..16, y 30..34
def _box_faces(x0, y0, x1, y1):
    return [((-1.0, 0.0), -x0, "w"), ((1.0, 0.0), x1, "e"), ((0.0, -1.0), -y0, "s"), ((0.0, 1.0), y1, "n")]
rr = R.RULESETS[R.ARCH].rule("arch_roof_edge")
rd = PL.roof_dims(mg, [PL.RoofOutline(301, _box_faces(-0.5, -0.5, 60.5, 40.5)),
                       PL.RoofOutline(302, _box_faces(10, 30, 16, 34), u"CRICKET", True)], rr, 96, R.paper_to_model,
                  0.125)
ov = [d for d in rd if d.refs[0][1] == 301]
cr = [d for d in rd if any(r[0] == "grid" for r in d.refs)]
check(len(ov) == 2 and sorted(round(abs(d.at_u[1] - d.at_u[0]), 3) for d in ov) == [41.0, 61.0] and
      all(r[0] == "fedge" for d in ov for r in d.refs),
      "roof edge: outside to outside each way, edge face to edge face")
check(len([d for d in rd if d.refs[0][1] == 302 or d.refs[-1][1] == 302]) == 3 and len(cr) == 1 and
      round(abs(cr[0].at_u[1] - cr[0].at_u[0]), 3) == 10.0,
      "a cricket: its size each way; its edge nearer a grid located (the edge on grid B needs none)")
par = [pw(401, (0, 40), (60, 40), (0, 1), 40, True, half=0.5), pw(402, (0, 0), (60, 0), (0, -1), 0, True, half=0.5),
       pw(403, (0, 0), (0, 40), (-1, 0), 0, True, half=0.333)]
pd = PL.parapet_dims(par, "arch_parapet", 96, R.paper_to_model)
check(len(pd) == 2 and sorted(round(abs(d.at_u[1] - d.at_u[0]), 3) for d in pd) == [0.666, 1.0] and
      [d.note for d in pd if round(abs(d.at_u[1] - d.at_u[0]), 3) == 1.0] == [u"TYP."] and
      [d.note for d in pd if round(abs(d.at_u[1] - d.at_u[0]), 3) == 0.666] == [u""],
      "parapet width: once per width, TYP. when more than one wall has it")
ar = R.RULESETS[R.ARCH]
check(ar.rule("arch_roof_points").takes(u"", u"ROOF DRAIN 4") and not ar.rule("arch_roof_points").takes(u"curb", u"")
      and ar.rule("arch_roof_edges").takes(u"", u"SKYLIGHT 4X4") and ar.rule("arch_roof_edges").takes(u"", u"WALK PAD")
      and not ar.rule("arch_roof_equipment").takes(u"", u"EQUIPMENT CURB") and ar.rule("arch_roof_equipment").takes(u"", u"RTU-1")
      and [r.key for r in ar.for_view(R.PLAN, R.ROOF) if r.kind not in ("grid_chain", "grid_overall")] ==
      ["arch_roof_edge", "arch_parapet", "arch_roof_points", "arch_roof_edges", "arch_roof_equipment", "arch_roof_pipes"],
      "arch roof plans: edge, parapet, drains / vents / hatch / ladder at centre, curbs / skylights / pads by edge")
# stairs on enlarged plans (decided 2026-12-11): a run 4 ft wide at x 12..16 going up +y from y 5 to y 15; grids
# 1 (x 0) and A (y 0), B (y 30): the side edges from grid 1 across the foot; the first riser 5 ft from grid A
sr = PL.StairRun(501, (0, 1), _box_faces(12, 5, 16, 15))
sdims, sskip = PL.stair_dims(mg, [sr], "arch_stairs", 48, R.paper_to_model, 0.125)
sx = [d for d in sdims if abs(d.u[0]) == 1.0]
sy = [d for d in sdims if abs(d.u[1]) == 1.0]
check(not sskip and len(sx) == 1 and [r[0] for r in sx[0].refs] == ["grid", "fedge", "fedge"] and
      [round(b_ - a_, 3) for a_, b_ in zip(sx[0].at_u, sx[0].at_u[1:])] == [12.0, 4.0] and sx[0].a[1] < 5,
      "stair run: side edges from the nearest grid (12'-0\", 4'-0\" wide), across the foot of the run")
check(len(sy) == 1 and ("fedge", 501, "s") in sy[0].refs and abs(abs(sy[0].at_u[1] - sy[0].at_u[0]) - 5.0) < 1e-9,
      "stair run: the first nosing (first riser face) to the nearest grid across the run")
check(R.RULESETS[R.ARCH].rule("arch_stairs").tiers == (R.ENLARGED,) and
      "arch_stairs" not in [r.key for r in R.RULESETS[R.ARCH].for_view(R.PLAN, R.FLOOR)],
      "stairs and shafts: enlarged plans only; overall plans leave them to the enlarged plan")
# a shaft 4 x 3 at x 20..24, y 10..13 inside 6" walls (inside faces on the outline)
shw = [pw(601, (19.75, 9.75), (24.25, 9.75), (0, -1), -9.75), pw(602, (19.75, 13.25), (24.25, 13.25), (0, 1), 13.25),
       pw(603, (19.75, 9.75), (19.75, 13.25), (-1, 0), -19.75), pw(604, (24.25, 9.75), (24.25, 13.25), (1, 0), 24.25)]
shd, bare = PL.shaft_dims(mg, [(701, [(20, 10), (24, 10), (24, 13), (20, 13)])], shw, "arch_shafts", 48,
                          R.paper_to_model, 0.125)
check(not bare and len(shd) == 2 and sorted(round(max(b_ - a_ for a_, b_ in zip(d.at_u, d.at_u[1:])), 3) for d in shd)
      == [10.0, 20.0] and all(sum(1 for r in d.refs if r[0] == "wall") == 2 for d in shd) and
      sorted(round(d.at_u[-1] - d.at_u[-2], 3) for d in shd) == [3.0, 4.0],
      "shaft: wall face to wall face each way (4'-0\" x 3'-0\"), located from the nearest grid")
# partial demolition: wall 801 (existing) x 0..10 and 802 (demolished) x 10..16 on y = 20
dw1 = pw(801, (0, 20), (10, 20), (0, 1), 20, phase="existing", ends={"end0": 0.0})
dw2 = pw(802, (10, 20), (16, 20), (0, 1), 20, phase="demolished", ends={"end1": 16.0})
dw1.ends["end1"] = 10.0
dd = PL.demo_dims(mg, [dw1, dw2], "arch_demo", 1.0)
check(len(dd) == 1 and dd[0].refs == [("grid", 3), ("wall", 801, "end1"), ("wall", 802, "end1")] and
      [round(x, 3) for x in dd[0].at_u] == [0.0, 10.0, 16.0],
      "partial demolition: the demolished piece's ends along the wall (the joint is the end of the wall that stays), from the grid")
check(not PL.demo_dims(mg, [dw2], "arch_demo", 1.0), "a wall demolished entirely: shown, not dimensioned")
# structural plans (decided 2026-12-11): beams to grid, beam systems once with their spacing, cantilevers to their
# end; slab edges from the column grids and slab openings
srs = R.RULESETS[R.STRUCT]
br = srs.rule("str_beams")
bm = [PL.Main(901, (0, 12), (30, 12)), PL.Main(902, (0, 0.01), (30, 0.01))]               # one off grid, one on
sysb = [PL.Main(910 + k, (32, 6 + 6 * k), (58, 6 + 6 * k)) for k in range(4)]        # a beam system @ 6'-0"
for b_ in sysb:
    b_.system = 77
cant = PL.Main(920, (6, 20), (-6, 20))          # supported at x = 6, past grid 1 (x = 0) by 6 ft
cant.free = [(-6, 20)]
bd, bsk = PL.beam_dims(mg, bm + sysb + [cant], br, 96, R.paper_to_model, 0.125)
loc = [d for d in bd if d.note != u"CANTILEVER"]
cn = [d for d in bd if d.note == u"CANTILEVER"]
check(not bsk and len([d for d in loc if any(r[1] == 901 for r in d.refs)]) == 1 and
      not [d for d in loc if any(r[1] == 902 for r in d.refs)] and
      all(r[2] == "FB" for d in loc for r in d.refs if r[0] == "item"),
      "beams: off-grid beam to grid at its centre plane along its length; a beam on a grid needs none")
sb = [d for d in loc if any(r[1] in (910, 911, 912, 913) for r in d.refs)]
check(len(sb) == 1 and getattr(sb[0], "oc", None) == {0: (4, 6.0)},
      "beam system: located once, its spacing (4 @ 6'-0\" O.C.) noted below")
check(len(cn) == 1 and [r[0] for r in cn[0].refs] == ["face", "grid"] and abs(cn[0].at_u[1] - cn[0].at_u[0] - 6.0) < 1e-9,
      "cantilever: its free end from the nearest grid along the beam")
sl = PL.SlabOutline(950, _box_faces(-1.0, -0.75, 61.0, 40.75) + [((1.0, 0.0), 20.0, "h1"), ((-1.0, 0.0), -24.0, "h2"),
                                                               ((0.0, 1.0), 10.0, "h3"), ((0.0, -1.0), -13.0, "h4")],
                    holes=[[(20, 10), (24, 10), (24, 13), (20, 13)]])
sd_, sbare = PL.slab_dims(mg, [sl], "str_slab_edge", 96, R.paper_to_model, 0.125)
edges = [d for d in sd_ if any(r[2] in ("w", "e", "s", "n") for r in d.refs if r[0] == "fedge")]
holes_ = [d for d in sd_ if d not in edges]
check(len(edges) == 2 and all([r[0] for r in d.refs].count("grid") >= 1 for d in edges) and
      sorted(round(d.at_u[1] - d.at_u[0], 3) for d in edges) == [0.75, 1.0] and
      [len(d.refs) for d in sorted(edges, key=lambda d: d.u[1])] == [3, 4],
      "slab edges: each way, edge - edge with the column grids between (deck edge 1'-0\" / 9\" past the grid)")
check(not sbare and len(holes_) == 2 and sorted(round(d.at_u[-1] - d.at_u[-2], 3) for d in holes_) == [3.0, 4.0],
      "slab opening: located from the grid and sized each way at the slab's faces round it")
check(srs.dim_words == ("STRUCT", "S-") and br.kind == "beam" and srs.rule("str_slab_edge").built,
      "structural plans take the project's structural dimension style; beams and slab edges are built")
# reflected ceiling plans (decided 2026-12-11): a 20 x 12 room, 2 ft tiles with lines at x = 1, 3, 5 ...; lights
# by tile count from the first full joint off the wall, not by strings
cw_ = [pw(1001, (-0.25, 0), (-0.25, 12), (-1, 0), 0.25), pw(1002, (20.25, 0), (20.25, 12), (1, 0), 20.25)]
ceil_ = PL.TileFloor(1100, [((1.0, 0.0), 1.0, 2.0, 1, 0)],
                     [((1.0, 0.0), 0.0, "e0", 0.0, 12.0), ((1.0, 0.0), 20.0, "e1", 0.0, 12.0),
                      ((0.0, 1.0), 0.0, "e2", 0.0, 20.0), ((0.0, 1.0), 12.0, "e3", 0.0, 20.0)])
lts_ = [(1, (6.0, 5.0), u"2x4 Troffer"), (2, (14.0, 5.0), u"2x4 Troffer"), (3, (9.0, 9.0), u"Linear Slot 4ft"),
        (4, (10.3, 1.0), u"Downlight")]
tn, tc, toff = PL.tile_counts([ceil_], cw_, lts_)
check(sorted(t for t, _p in tn if abs(_p[1] - 5.5) < 1e-6) == [u"2 TILES", u"4 TILES"],
      "RCP: troffers counted in tiles from the first full joint (2 before its tile), then centre to centre (4)")
check(u"4 TILES" in [t for t, _p in tn if abs(_p[1] - 9.5) < 1e-6] and sorted(tc) == [1, 2, 3],
      "RCP: a linear fixture sits on a line and is counted line to line; every light on the grid is counted")
check(toff == [(4, u"not centred in a tile")] and 4 not in tc,
      "RCP: a downlight off its tile's centre is reported and left to a dimension, not counted")
tn1, _tc1, _o1 = PL.tile_counts([ceil_], cw_, [(1, (4.0, 5.0), u"Downlight")])
check([t for t, _p in tn1] == [u"1 TILE"], "RCP: one tile reads 1 TILE")
cg_ = R.RULESETS[R.ELEC].rule("elec_ceiling_grid")
check(cg_ is not None and cg_.views == (R.CEILING,) and R.RULESETS[R.ARCH].rule("arch_ceiling_grid").built,
      "RCP: the ceiling grid rule on architectural and electrical reflected ceiling plans")
# elevations / sections (decided 2026-12-11): heights from the level below, the reach range, wall jogs
from autodim import elev as EL_
lv_ = [PL.GridLine(2001, (0, 0), (40, 0), u"L1"), PL.GridLine(2002, (0, 14), (40, 14), u"L2")]
hrows = [{"id": 1, "what": "ceiling", "y": 9.0, "x": 10, "side": "B", "type": 5},
         {"id": 2, "what": "ceiling", "y": 10.0, "x": 20, "side": "B", "type": 5},        # a jog: two heights
         {"id": 3, "what": "light", "y": 8.0, "x": 5, "side": "B", "type": 6},
         {"id": 4, "what": "light", "y": 8.0, "x": 15, "side": "B", "type": 6},            # same: TYP.
         {"id": 5, "what": "parapet", "y": 17.5, "x": 30, "side": "T", "type": 7}]
labels_ = dict((k, v[0]) for k, v in R.ELEV_HEIGHT_KINDS.items())
hd = EL_.heights(lv_, hrows, 1.0, labels=labels_)
cl = [d for d in hd if d.rule_key == "elev_ceiling"]
check(len(cl) == 2 and sorted(round(d.at_u[1] - d.at_u[0], 3) for d in cl) == [9.0, 10.0] and
      all(d.refs[0] == ("grid", 2001) and d.refs[1][0] == "face" and d.note == u"CLG." for d in cl),
      "elevations: each ceiling height from the level below to its underside (a jog shows as two heights)")
li = [d for d in hd if d.rule_key == "elev_light"]
check(len(li) == 1 and li[0].note == u"CLR. TYP.", "elevations: clearance under lights, once per type and height, TYP.")
pp = [d for d in hd if d.rule_key == "elev_parapet"]
check(len(pp) == 1 and pp[0].refs[0] == ("grid", 2002) and abs(pp[0].at_u[1] - pp[0].at_u[0] - 3.5) < 1e-9,
      "elevations: top of parapet from the level below it")
rc = EL_.reach_check(lv_, [{"id": 8, "y0": 4.5, "y1": 4.6}, {"id": 9, "y0": 3.0, "y1": 3.9},
                           {"id": 10, "y0": 0.2, "y1": 1.0}], R.REACH_LO_IN, R.REACH_HI_IN)
check([i for i, _w in rc] == [8, 10] and u"48" in rc[0][1] and u"15" in rc[1][1],
      "shelves: over 48\" or under 15\" above the floor reported (ADA reach range)")
jg = EL_.wall_jogs([(0.0, "a", -1), (0.5, "b", 1), (0.33, "c", -1), (0.83, "d", 1), (10.0, "e", -1)], -2.0)
check(len(jg) == 2 and all(abs(d.at_u[1] - d.at_u[0] - 0.33) < 1e-9 for d in jg),
      "sections: a wall that steps (faces within 2 ft) dimensioned face to face; walls far apart are not jogs")
check(R.ELEV_HEIGHTS[R.STRUCT] == ("beam", "bearing") and "equipment" in R.ELEV_HEIGHTS[R.MECH],
      "elevations: top of steel and bearing (structural), equipment heights (mechanical)")
# curved grids (decided 2026-12-11): concentric arcs radially, radial grids by angle
import math as _m
arcs_ = [PL.ArcGrid(3001, (0, 0), 20.0, 0.0, _m.pi / 2), PL.ArcGrid(3002, (0, 0), 30.0, 0.0, _m.pi / 2),
         PL.ArcGrid(3003, (100, 0), 10.0, 0.0, 1.0)]
rg_ = [PL.GridLine(3101, (0, 0), (35, 0)), PL.GridLine(3102, (0, 0), (0, 35)),
       PL.GridLine(3103, (0, 0), (24.75, 24.75)), PL.GridLine(3104, (5, 1), (40, 1))]
ad_ = PL.arc_grid_dims(arcs_, rg_, 2.0)
rad_ = [x for x in ad_ if x["kind"] == "radial"]
ang_ = [x for x in ad_ if x["kind"] == "angular"]
check(len(rad_) == 1 and rad_[0]["refs"] == [3001, 3002] and abs(_m.hypot(*rad_[0]["p1"]) - 30.0) < 1e-9,
      "arc grids: concentric arcs on one radial string; a lone arc has none")
check(len(ang_) == 2 and [x["refs"] for x in ang_] == [[3101, 3103], [3103, 3102]] and abs(ang_[0]["r"] - 32.0) < 1e-9,
      "radial grids: each next pair by angle, outside the outermost arc; a grid off the centre is not radial")
# window gestures (decided 2026-12-11)
from autodim import scene as SC_
pl_ = [{"id": "a", "ticks": [(1, 1), (5, 1)], "a": (1, 1), "b": (5, 1), "u": (1.0, 0.0)},
       {"id": "b", "ticks": [(1, 1), (25, 1)], "a": (1, 1), "b": (25, 1), "u": (1.0, 0.0)}]
check(SC_.strings_in_box(pl_, ((10, 10), (0, 0))) == ["a"], "Ctrl+drag: the strings wholly inside the box")
wl_ = [{"id": 1, "poly": [(0, 0), (20, 0), (20, 0.5), (0, 0.5)]},
       {"id": 2, "poly": [(0, 0), (0, 15), (0.5, 15), (0.5, 0)]},
       {"id": 3, "poly": [(0, 3), (20, 3), (20, 3.5), (0, 3.5)]}]
check(SC_.corner_walls(wl_, (0.2, 0.2), 0.75) == (1, 2) and SC_.corner_walls(wl_, (10, 0.2), 0.75) is None,
      "corner click: the two walls meeting there; along one wall is no corner")
off_ = SC_.drag_offset(pl_[0], (3, 1), (4, 3.5))
check(off_ == (0.0, 2.5) and SC_.moved(pl_[0], off_)["ticks"][0] == (1, 3.5),
      "drag a string: only the part across its line moves it")
# presets kept in the project (decided 2026-12-11): every setting in groups, applied to a copy of the rule set
from autodim import presets as PS_
rs0 = R.RULESETS[R.ARCH]
check(set(f[0] for f in PS_.FIELDS) == set(PS_.GROUPS) and all(PS_.get(rs0, f[1]) is not None for f in PS_.FIELDS),
      "presets: every field belongs to a group and is a rule set setting")
rs1 = PS_.applied(rs0, {"first_string_in": 0.75, "wall_face": "finish", "tb_margins_in.2": 1.5,
                        "wall_face_bad": 1, "round_in": -1, "min_spacing_ratio": 2.0})
check(rs1.first_string_in == 0.75 and rs1.wall_face == "finish" and rs1.tb_margins_in[2] == 1.5 and
      rs1.round_in == rs0.round_in and rs1.min_spacing_ratio == rs0.min_spacing_ratio and
      rs0.first_string_in == 0.5 and rs0.tb_margins_in[2] == 0.5,
      "presets: values applied to a copy; bad or unknown values ignored; the built rule set unchanged")
h_ = PS_.Holder(R.ARCH, {"first_string_in": 0.75})
h_.tb_margins_in__0 = 1.0
check(PS_.diff(R.ARCH, h_.values()) == {"first_string_in": 0.75, "tb_margins_in.0": 1.0},
      "presets: the window's form edits a holder; a preset keeps only what differs")
st_ = PS_.put(PS_.loads(None), PS_.new_preset(u"Office", {"first_string_in": 0.75}))
st2 = PS_.loads(PS_.dumps(st_))
check(st2["active"] == u"Office" and PS_.find(st2, u"Office")["values"] == {"first_string_in": 0.75} and
      PS_.find(st2, u"Office")["window"]["underlay"] is False and PS_.loads(u"{bad")["presets"] == [] and
      PS_.take_out(st2, u"Office")["active"] is None,
      "presets: saved as text and read back; the raster underlay is off by default; bad text reads as none")
# reconcile (decided 2026-12-11): any dimension in the view, one undo, every change listed
pd_ = [PL.Dim("x", [("grid", 1), ("grid", 2)], (0, 10), (30, 10)),
       PL.Dim("x", [("grid", 1), ("wall", 5, "f"), ("grid", 2)], (0, 20), (30, 20))]
ex_ = [(101, frozenset([1, 2]), (0, 10.1), (30, 10.1), []),                 # keep (within 1/2')
       (102, frozenset([1, 2]), (0, 10.0), (30, 10.0), [(0, u"30'-0\"")]),  # duplicate of 101
       (103, frozenset([1, 5]), (0, 24), (30, 24), []),                     # subset of the second: rebuild
       (104, frozenset([1, 2]), (0, 3), (0, 30), [(0, u"EQ"), (1, u"12'-6 1/2\"")])]   # another direction
ac_, dr_ = PL.reconcile(pd_, ex_, 0.5, lambda d: d.rule_key + str(sorted(d.key())))
check(("duplicate", 102, 101) in ac_ and ("rebuild", 103, "x[1, 2, 5]") in ac_ and
      ("correct", 104, 1) in ac_ and not [a for a in ac_ if a[1] == 101] and dr_ == set(["x[1, 2]"]),
      "reconcile: kept, duplicate taken out, a smaller string rebuilt, a typed length cleared; EQ kept")
ex2 = [(105, frozenset([1, 2]), (0, 14), (30, 14), [])]
ac2, dr2 = PL.reconcile(pd_, ex2, 0.5, lambda d: d.rule_key + str(sorted(d.key())))
check(ac2 == [("move", 105, (0.0, -4.0))] and dr2 == set(["x[1, 2]"]),
      "reconcile: a dimension on the plan's references but another line moves there; not placed twice")
# curved walls drawn in the backdrop (2026-12-11)
awp = SC.arc_wall_poly((0.0, 0.0), 10.0, 0.0, 3.14159265358979 / 2, 1.0, n=4)
check(len(awp) == 10 and abs(awp[0][0] - 10.5) < 1e-9 and abs(awp[4][1] - 10.5) < 1e-9 and abs(awp[5][1] - 9.5) < 1e-9
      and abs(awp[-1][0] - 9.5) < 1e-9, "curved wall: the band round its arc, outer arc then inner back")
# Add string in elevations (decided 2026-12-11)
esn_ = {"grids": [{"id": 1, "p0": (-5, 0), "p1": (40, 0)}, {"id": 2, "p0": (-5, 12), "p1": (40, 12)},
                  {"id": 3, "p0": (0, -5), "p1": (0, 20)}],
        "marks": [{"id": 50, "box": (10, 2.5, 13, 3.0)}], "walls": [{"id": 60, "poly": [(0, 0), (30, 0), (30, 14), (0, 14)]}]}
hs_, why_ = EL_.hand_string([("grid", 1), ("item", 50), ("grid", 2), ("grid", 3)], esn_, 1.0)
check(why_ is None and [r[0] for r in hs_["refs"]] == ["grid", "item", "grid"] and hs_["at_u"] == [0, 2.5, 12] and
      hs_["u"] == (0.0, 1.0) and hs_["a"][0] == 14.0,
      "elevation Add string: a level picked makes a height string (the item's bottom); a grid across is left out")
hs2, _w = EL_.hand_string([("grid", 3), ("item", 50)], esn_, 1.0)
d2_ = EL_.dim_from(hs2)
check(d2_.refs == [("grid", 3), ("item", 50, "E")] and d2_.at_u == [0, 10] and d2_.a[1] == 1.5,
      "elevation Add string: a grid makes a string across, below what it measures")
check(EL_.hand_string([("item", 50)], esn_, 1.0)[0] is None, "elevation Add string: one pick is not a string")
lb = LN.plan(PB, [], [], [], "lean", 96, R.paper_to_model)
check(lb["metrics"]["located"] == lb["metrics"]["targets"] and all(min(d.a[1], d.b[1]) > -1 for d in lb["dims"]),
      "bump-out plan: the partition is located from the wall the string meets, not past the bump-out")

# --- construction order (03_Engine.md section 0) --------------------------------------------------------------
check(R.view_purpose(False, u"DIMENSION PLAN - LEVEL 01") == "construction" and
      R.view_purpose(False, u"ENLARGED FURNITURE PLAN - LEVEL 01 - AREA B") == "furniture" and
      R.view_purpose(False, u"ENLARGED DIMENSION PLAN - AREA D") == "enlarged" and
      R.view_purpose(True, u"CONSTRUCTION PLAN - RCP") == "rcp" and R.view_purpose(False, u"DEMO PLAN") == "demolition"
      and R.view_purpose(False, u"FINISH PLAN - LEVEL 01") == "finish", "view purpose from the plan type and name")


def _walls(**phase):
    out = []
    for w in PW:
        x = pw(w.id, w.p0, w.p1, w.o, 0, w.exterior)
        x.faces = dict(w.faces)
        x.phase = phase.get("w%d" % w.id, "new")
        out.append(x)
    return out
ex = LN.plan(_walls(w31="existing"), LG, [], [], "lean", 96, R.paper_to_model)
refs_ex = [r for d in ex["dims"] for r in d.refs]
check(not [r for r in refs_ex if r[1] == 31 and r[2].startswith("core")] and
      ex["metrics"]["targets"] == 2 and not ex["unlocated"],
      "existing wall to remain: a datum at its finish face, never its core, and not a target")
dm = LN.plan(_walls(w32="demolished"), LG, [], [], "lean", 96, R.paper_to_model)
check(not [r for d in dm["dims"] for r in d.refs if r[:2] == ("wall", 32)] and dm["metrics"]["targets"] == 2,
      "demolished wall: left out entirely")
fin = LN.plan(PW, LG, [], [], "lean", 96, R.paper_to_model, office_face="finish")
check(all(r[2] in ("ext", "int") for d in fin["dims"] for r in d.refs if r[0] == "wall"),
      "office standard finish faces: every wall reference is a finish face")
check(all(r[2].startswith("core") for d in res["lean"]["dims"] for r in d.refs if r[0] == "wall"),
      "default: new walls by core face")
dfr = LN.plan(PW, LG, LO, LI, "lean", 96, R.paper_to_model, defer={32: "A-111B", 52: "A-111B", 61: "A-112B"})
ids_d = set(r[:2] for d in dfr["dims"] for r in d.refs)
check(not ids_d & {("wall", 32), ("open", 52), ("item", 61)} and dfr["metrics"]["deferred"] == 3 and not dfr["unlocated"],
      "elements dimensioned on an enlarged plan are not dimensioned again")
FI = LI + [LN.LeanItem(63, (10, 30), (1, 0), (0, 1), "furniture", "lean_furniture", "Banquette")]
fu = LN.plan(PW, LG, LO, FI, "lean", 48, R.paper_to_model, purpose="furniture")
fu_refs = [r for d in fu["dims"] for r in d.refs]
check(_count(fu["dims"], ("item", 63)) == 2 and not [r for r in fu_refs if r[0] == "open"] and
      fu["metrics"]["targets"] == 3 and all(r[2] in ("ext", "int") for r in fu_refs if r[0] == "wall"),
      "furniture plan: fixed furniture and fixtures from finish faces; walls are datums, doors not dimensioned")
fl = LN.plan(PW, LG, LO, FI, "layout", 48, R.paper_to_model, purpose="furniture")
check(any(r[0] == "wall" for d in fl["dims"] for r in d.refs) and not fl["unlocated"],
      "furniture plan, layout theme: built partitions are valid datums for fixtures")
fp = LN.plan(PW, LG, LO, FI, "lean", 48, R.paper_to_model, purpose="finish", office_face="core")
check(fp["dims"] and all(r[2] in ("ext", "int") for d in fp["dims"] for r in d.refs if r[0] == "wall"),
      "finish plan: walls to the finish face even when the office standard is core")
cs = LN.plan(PW, LG, LO, FI, "lean", 96, R.paper_to_model)
check(_count(cs["dims"], ("item", 63)) == 0, "construction plan: furniture is not dimensioned")
check(not LN.plan(PW, LG, LO, LI, "lean", 96, R.paper_to_model, purpose="rcp")["dims"],
      "reflected ceiling plan: no wall or item strings (ceiling set-out is its own rule)")
views_ = [(((15, -1), (45, 25)), "A-111B", "enlarged"), (((45, 25), (61, 41)), "A-112B", "furniture")]
dd = LN.deferred(PW, LO, LI, views_)
check(dd.get(32) == "A-111B" and 31 not in dd and dd.get(61) == "A-112B" and 52 not in dd and 11 not in dd,
      "deferred: walls wholly inside an enlarged dimension plan, items inside any larger-scale plan; never exterior")

# --- EQ and repetition ------------------------------------------------------------------------------------------
BOX = [pw(71, (0, 20), (30, 20), (0, 1), 20, True), pw(72, (0, 0), (30, 0), (0, -1), 0, True),
       pw(73, (0, 0), (0, 20), (-1, 0), 0, True), pw(74, (30, 0), (30, 20), (1, 0), 30, True)]
cen = LN.plan(BOX, [], [], [LN.LeanItem(81, (15, 10), (1, 0), (0, 1), "item", "x", "Table")], "lean", 48,
              R.paper_to_model)
check(len(cen["dims"]) == 2 and all(d.eq and d.overrides == {0: "EQ", 1: "EQ"} and len(d.refs) == 3
                                    for d in cen["dims"]) and cen["metrics"]["eq"] == 2,
      "an item centred in the room: one EQ string each way, wall - item - wall")
off = LN.plan(BOX, [], [], [LN.LeanItem(81, (11, 10), (1, 0), (0, 1), "item", "x", "Table")], "lean", 48,
              R.paper_to_model)
check([d.eq for d in off["dims"]].count(True) == 1, "off centre one way: that way is measured, the other is EQ")
row = [LN.LeanItem(90 + k, (4.0 * (k + 1), 5), (1, 0), (0, 1), "item", "x", "Lavatory") for k in range(5)]
rp = LN.plan(BOX, [], [], row, "lean", 48, R.paper_to_model)
ew = [d for d in rp["dims"] if any(r[1] == 90 for r in d.refs) and abs(d.a[1] - d.b[1]) < 1e-9]
check(len(ew) == 1 and [r[1] for r in ew[0].refs] == [73, 90, 94] and ew[0].overrides == {1: ("rep", 4, 4.0)}
      and sorted(ew[0].counted) == [91, 92, 93] and rp["metrics"]["repeats"] == 1,
      "five lavatories 4 ft apart: datum to the first, then '4 @ 4'-0\"' to the last; the middle three by count")
ns = [d for d in rp["dims"] if abs(d.a[0] - d.b[0]) < 1e-9]
check(len(ns) == 1 and rp["metrics"]["strings"] == 2 and not rp["unlocated"],
      "the row on one line: one N-S dimension locates the line, the others align with it")
check(sorted(ns[0].counted) == [91, 92, 93, 94], "the aligned lavatories ride on that dimension (coverage counts them)")
rec = SC.planned_record(ew[0], {}, lambda d: "x")
check(SC.seg_texts(rec) == [SC.ft_in(4.2), u"4 @ 4'-0\""] and set([90, 91, 92, 93, 94]) <= set(rec["ids"]),
      "preview text: the measured segment, then '4 @ 4'-0\"'; the counted lavatories are in its coverage ids")
pair = [LN.LeanItem(95, (9, 6), (1, 0), (0, 1), "item", "x", "Toilet"),
        LN.LeanItem(96, (9, 3), (1, 0), (0, 1), "item", "x", "Grab bar")]
pr = LN.plan(BOX, [], [], pair, "lean", 48, R.paper_to_model)
check(not pr["unlocated"] and sum(1 for d in pr["dims"] for r in d.refs if r[0] == "item") == 3,
      "a grab bar on the toilet's centre line: located with it by one reference (no zero-length segment)")
three = LN.plan(BOX, [], [], row[:3], "lean", 48, R.paper_to_model)
check(not any(o != "EQ" for d in three["dims"] for o in d.overrides.values()),
      "three in a row: every spacing still measured (repetition starts at four)")

# --- toilet partitions (panels) ----------------------------------------------------------------------------------
# A restroom 0..30 x 0..20 (core faces -0.2 / 30.2 etc.); a stall run against the south wall: panels at x = 3.25,
# 6.5, 9.75, 13 (3'-3" apart), 5 ft deep; a toilet centred in each stall, its grab bar on the stall's left panel.
PAN = [LN.Panel("p%d" % k, 200, (x, -0.2), (x, 5.0), (1, 0), x - 1.0 / 24, x + 1.0 / 24)
       for k, x in enumerate((3.25, 6.5, 9.75, 13.0))]
STALL = [LN.LeanItem(210 + k, ((a + b) / 2.0, 2.0), (1, 0), (0, 1), "item", "x", "Toilet")
         for k, (a, b) in enumerate(((-0.2, 3.25 - 1.0 / 24), (3.25 + 1.0 / 24, 6.5 - 1.0 / 24),
                                     (6.5 + 1.0 / 24, 9.75 - 1.0 / 24), (9.75 + 1.0 / 24, 13.0 - 1.0 / 24)))]
st = LN.plan(BOX + [p.as_wall() for p in PAN], [], [], STALL, "lean", 48, R.paper_to_model, purpose="furniture")
pan_refs = [r for d in st["dims"] for r in d.refs if r[0] == "panel"]
check(not st["unlocated"] and st["metrics"]["targets"] == 8, "stalls: every panel and every toilet located")
check(any(d.eq for d in st["dims"] if any(r[0] == "item" for r in d.refs) and
          any(r[0] in ("panel", "wall") for r in d.refs)),
      "a toilet centred in its stall: EQ between the stall's panels")
check(pan_refs and all(r[2] in ("ext", "int") for r in pan_refs), "panels are measured at a face, not a centre line")
check(LN.plan(BOX + [p.as_wall() for p in PAN], [], [], [], "lean", 96, R.paper_to_model,
              purpose="finish")["metrics"]["targets"] == 0, "finish plan: toilet partitions are not dimensioned")

# --- reach, field tolerance, typical ------------------------------------------------------------------------------
# Three hose bibbs along the south wall, each 2 ft off it but at different x: before, three strings; the wall
# blocks nothing between them, so one string can pass all three. Three wall-mounted dispensers at 1'-6" off the
# west wall in three rooms (separated by partitions) read as one TYP.
HB = [LN.LeanItem(300 + k, (5.0 + 9 * k, 2.0), (1, 0), (0, 1), "item", "x", "Hose bibb") for k in range(3)]
hb = LN.plan(BOX, [], [], HB, "lean", 48, R.paper_to_model)
check(not hb["unlocated"] and sum(1 for d in hb["dims"] if abs(d.a[0] - d.b[0]) < 1e-9) == 1,
      "items in one room at the same distance off a wall: one string N-S (they align), not three")
ew_hb = [d for d in hb["dims"] if abs(d.a[1] - d.b[1]) < 1e-9]
check(len(ew_hb) == 1 and sum(1 for r in ew_hb[0].refs if r[0] == "item") >= 2,
      "and one E-W string passes them all (witness lines reach across the room)")
ROOMS = BOX + [pw(330, (10, 0), (10, 20), (1, 0), 10), pw(331, (20, 0), (20, 20), (1, 0), 20)]
DS = [LN.LeanItem(340 + k, (10.0 * k + 0.2 + 1.5, 3.0 + 6 * k), (1, 0), (0, 1), "item", "x", "Dispenser")
      for k in (1, 2)]       # 1'-6" off the core face of each partition (rooms 2 and 3)
ty = LN.plan(ROOMS, [], [], DS, "lean", 48, R.paper_to_model)
check(ty["metrics"]["typical"] >= 1 and not ty["unlocated"],
      "the same dispenser the same distance off its room's west partition in two rooms: dimensioned once, TYP.")
near = LN.plan(BOX, [], [], [LN.LeanItem(350, (15, 20.2 - 0.05), (1, 0), (0, 1), "item", "x", "Hand dryer")],
               "lean", 48, R.paper_to_model)
check(not [d for d in near["dims"] if abs(d.a[0] - d.b[0]) < 1e-9 and any(r[1] == 350 for r in d.refs)],
      "an item within 1\" of a wall face is against it: no dimension that way")

# --- short segments ------------------------------------------------------------------------------------------------
# A sink 3 ft off the west wall, a dishwasher 2" past it, a mixer 6 ft further: one chain would carry a 2" segment.
# The engine stops the string before the cramped pair and measures the next fixture from the wall on its own.
KIT = [LN.LeanItem(360, (3.0, 5.0), (1, 0), (0, 1), "item", "x", "Sink"),
       LN.LeanItem(361, (3.0 + 2 / 12.0, 5.0), (1, 0), (0, 1), "item", "x", "Dishwasher"),
       LN.LeanItem(362, (9.0, 5.0), (1, 0), (0, 1), "item", "x", "Mixer")]
kit = LN.plan(BOX, [], [], KIT, "lean", 48, R.paper_to_model)
kit_segs = [b - a for d in kit["dims"] for a, b in zip(d.at_u, d.at_u[1:])]
check(not kit["unlocated"] and min(kit_segs) > 0.5,
      "fixtures 2\" apart are not chained: no segment under 6\" (each from the wall instead)")
check(all(abs(d.min_seg - R.paper_to_model(0.375, 48)) < 1e-9 for d in kit["dims"]),
      "every planned dimension carries the length its text needs, for moving text out in Revit")

# --- what a plan is for: importance and legibility -------------------------------------------------------------
def li(i, pt, label, room=None, area=None, z=0.0):
    x = LN.LeanItem(i, pt, (1, 0), (0, 1), "item", "x", label)
    x.room, x.room_area, x.z_lo = room, area, z
    return x
check(LN.importance(li(1, (0, 0), u"Floor Drain - Rectangular"), "furniture") == 0 and
      LN.importance(li(2, (0, 0), u"Downpipe_RainwaterSystem_Guttercrest"), "construction") == 0 and
      LN.importance(li(3, (0, 0), u"Sink_Floor_12x12"), "furniture") == 0,
      "drains, floor sinks and downpipes are located by the MEP drawings, not dimensioned on floor plans")
check(LN.importance(li(4, (0, 0), u"Exit Sign_Ceiling", z=8.5), "furniture") == 0 and
      LN.importance(li(5, (0, 0), u"Exit Sign_Ceiling", z=8.5), "rcp") == 1,
      "a ceiling-mounted item is for the reflected ceiling plan, not the floor plan")
cs = li(8, (0, 0), u"Exit Sign_Ceiling", z=1.0)
cs.ceiling = True
check(LN.importance(cs, "furniture") == 0, "hosted on a ceiling counts as ceiling-mounted whatever its box says")
check(LN.importance(li(6, (0, 0), u"Parametric Banquet Seating 10"), "furniture") == 1 and
      LN.importance(li(7, (0, 0), u"Grab Bar - Horizontal", z=2.8), "furniture") == 1,
      "furniture and wall-mounted accessories stay")
# 1/8" plan: a 5,500 SF hall with 8 tables (0.1 per sq in on paper) is open; a 400 SF restroom with 20
# fixtures (3 per sq in) is crowded. Both are covered by an enlarged plan on a sheet: only the restroom defers.
HALL = [li(400 + k, (10 + 8 * k, 10), u"Table", "hall", 5500.0) for k in range(8)]
WC = [li(420 + k, (100 + k, 5), u"Lavatory", "wc", 400.0) for k in range(20)]
dense = LN.dense_items(HALL + WC, 96)
check(dense == set(x.id for x in WC), "crowded rooms at the view scale are the restroom's fixtures, not the hall's tables")
dfr = LN.deferred([], [], HALL + WC, [(((0, 0), (200, 50)), "A-112A", "furniture")], dense=dense)
check(set(dfr) == set(x.id for x in WC), "the enlarged plan takes the restroom; the hall's layout stays on the overall plan")
check(LN.dense_items([li(450, (0, 0), u"Chair")], 96) == {450}, "an item with no room read defers as before")
ex = LN.plan(BOX, [], [], [li(460, (5, 5), u"Floor Drain"), li(461, (9, 6), u"Lavatory")], "lean", 48,
             R.paper_to_model, purpose="furniture")
check(ex["metrics"]["not_this_plan"] == 1 and [i for i, _l in ex["skipped"]] == [460] and not ex["unlocated"],
      "the plan skips what it is not for and reports it")

# --- room walls before grids -------------------------------------------------------------------------------------
# A grid line at x = 4 runs through the room between the west wall and a table at x = 9. In a construction plan the
# table may hang from the grid; in a furniture plan the grid is behind the finishes: the string runs from the wall.
GX = [PL.GridLine(600, (4, -5), (4, 25), name=u"2")]
TB = [li(601, (9, 6), u"Banquet table")]
fp = LN.plan(BOX, GX, [], TB, "lean", 48, R.paper_to_model, purpose="furniture")
ew = [d for d in fp["dims"] if any(r[0] == "item" and r[2] == "LR" for r in d.refs)]
check(ew and all(r[0] != "grid" for d in ew for r in d.refs),
      "furniture plan: the table is measured from the room's wall, passing over the grid line")
GO = [PL.GridLine(602, (4, -5), (4, 25), name=u"2")]
only = LN.plan([pw(71, (0, 20), (30, 20), (0, 1), 20.0, ext=True)], GO, [], [li(603, (9, 6), u"Banquet table")],
               "lean", 48, R.paper_to_model, purpose="furniture")
check(not only["unlocated"], "with no wall that way, a grid still serves")

# --- rows of tables ----------------------------------------------------------------------------------------------
# Two banquet rows in the 30 x 20 box, 4 tables at 5 ft on centre each, the first at x = 6; row lines at y = 6 and
# y = 14. Expected: the first table of each row from the west wall with "@ 5'-0" O.C." under it (not every table),
# and the row lines in one chain across the room wall to wall.
def row_item(i, y, x0=6.0):
    x = li(i, (x0, y), u"Arrayed Items 8 Seats Array")
    x.row = LN.Row([(x0 + 5 * k, y) for k in range(4)], 5.0)
    return x
rw = LN.plan(BOX, [], [], [row_item(700, 6.0), row_item(701, 14.0)], "lean", 48, R.paper_to_model,
             purpose="furniture")
along = [d for d in rw["dims"] if any(r[0] == "arr" and r[2] in ("lo", "hi") for r in d.refs)]
across = [d for d in rw["dims"] if any(r[0] == "arr" and r[2] == "row" for r in d.refs)]
check(not rw["unlocated"] and along and all(d.oc for d in along) and
      all(list(d.oc.values())[0] == (4, 5.0) for d in along),
      "each row: its end table from a wall, the spacing as an O.C. note, no dimension to every table")
check(len(across) == 1 and [r[0] for r in across[0].refs].count("arr") == 2,
      "the row lines in one chain across the room from a wall")
check(len(along) == 1 and 701 in along[0].counted,
      "the second row starts in line with the first: located by alignment, one dimension serves both")
lo_end = [r for d in along for r in d.refs if r[0] == "arr" and r[2] == "lo"]
check(all(abs(r[3] - (6.0 + 0.0)) < 1e-6 or abs(r[3] - 21.0) < 1e-6 for d in along for r in d.refs if r[0] == "arr"),
      "a row's end reference sits on its first or last table centre")

# Staggered rows (03_Engine.md section 10, lesson 5): four rows, two types (first table at x = 6 and at x = 8.5).
# One dimension per row type along the rows; the rows of a type start in line and are counted, not dimensioned.
sg = LN.plan(BOX, [], [], [row_item(710, 3.0), row_item(711, 7.5, 8.5), row_item(712, 12.0), row_item(713, 16.5, 8.5)],
             "lean", 48, R.paper_to_model, purpose="furniture")
sg_along = [d for d in sg["dims"] if any(r[0] == "arr" and r[2] in ("lo", "hi") for r in d.refs)]
sg_ends = sorted(round(r[3], 3) for d in sg_along for r in d.refs if r[0] == "arr" and r[2] in ("lo", "hi"))
check(not sg["unlocated"] and len(sg_ends) == 2 and len(set(sg_ends)) == 2,
      "staggered rows: one dimension per row type, the other rows of each type located by alignment")

# --- what the plan leaves out, and why (lesson 10) ---------------------------------------------------------------
lo_items = [li(470, (5, 5), u"Floor Drain"), li(471, (6, 5), u"Floor Drain"), li(472, (9, 6), u"Lavatory"),
            li(473, (12, 6), u"Exit Sign_Ceiling", z=8.5), li(474, (15, 6), u"Wire Shelving"),
            li(475, (18, 6), u"Wire Shelving")]
lo = LN.plan(BOX, [], [], lo_items, "lean", 48, R.paper_to_model, purpose="furniture",
             defer={474: "A-112", 475: "A-112"})
why = dict((r, (n, c, ids)) for r, n, c, ids in lo["left_out"])
check(why[LN.WHY_MEP][0] == 2 and why[LN.WHY_MEP][1] == [(u"Floor Drain", 2)] and
      why[LN.WHY_CEILING][2] == [473] and why[u"Set out on A-112"][0] == 2,
      "left out: grouped by reason (MEP point, ceiling-mounted, set out on the enlarged sheet) with the kinds")
lines = LN.left_out_lines(lo["left_out"])
check(any(u"A-112" in x and u"2 Wire Shelving" in x for x in lines) and len(lines) == 3,
      "left out: one report line per reason, naming the sheet and what it holds")
check(LN.left_out([(u"a", u"X", 1), (u"a", u"X", 1), (u"a", u"Y", 2)])[0][1] == 2,
      "left out: an element counts once per reason")

check(LN.importance(li(476, (0, 0), u"Water Closet - Flush Valve - Floor Mounted"), "furniture") == 1 and
      LN.importance(li(477, (0, 0), u"Urinal - Flush Valve"), "restroom") > 1 and
      LN.importance(li(478, (0, 0), u"Gas Shutoff Valve"), "furniture") == 0,
      "a flush-valve water closet or urinal is a fixture; a valve on its own is still an MEP point")

# --- existing dimensions that are not this plan's (lesson 8; decided 2026-12-11: flag, remove on the user's click) --
op = LN.off_purpose([(1, ["wall"], u""), (2, ["door", "wall"], u""), (3, ["grid"], u""), (4, ["item", "wall"], u""),
                     (5, ["wall"], u"CLEAR"), (6, [], u""), (7, ["other", "wall"], u"")], "furniture")
check([i for i, _w in op] == [1, 2, 3] and all(w == LN.OFF_SHELL for _i, w in op),
      "furniture plan: shell, opening and grid dimensions are flagged; one to an item, a CLEAR width or an unread one stays")
check(LN.off_purpose([(1, ["wall"], u"")], "construction") == [] and LN.off_purpose([(1, ["wall"], u"")], "restroom") == [],
      "other plans: nothing flagged (walls and openings are theirs)")

# --- clear aisles (decided 2026-12-11: clear widths to chair backs and equipment faces) --------------------------
# A banquet hall: six rows of seating 40 ft long and 8 ft deep to the chair backs. Rows 1-3 a foot apart (the
# chairs interleave: no aisle), an 11.8 ft cross aisle, rows 4-6 a foot apart again. One CLEAR dimension, across
# the cross aisle, chair back to chair back.
def abox(i, x0, y0, x1, y1, label=u"8 Seats Array", room="hall"):
    return PL.AisleBox(i, room, (x0, y0, x1, y1), label)
HALLB = [abox(10 + k, 0, y, 40, y + 8) for k, y in enumerate((0, 9, 18, 37.8, 46.8, 55.8))]
ad = PL.aisle_dims(HALLB, "lean_aisles")
check(len(ad) == 1 and ad[0].note == u"CLEAR" and ad[0].at_u == [26, 37.8] and ad[0].u == (0.0, 1.0) and
      [r[:3] for r in ad[0].refs] == [("face", 12, 1), ("face", 13, -1)] and ad[0].exact,
      "aisles: the cross aisle between seating groups, chair back to chair back; a 1 ft gap is not an aisle")
# A storage room: a row of four shelving units along each long wall and an island of two rows back to back.
# The two aisles are equal (5.23 ft): one dimension, TYP. Units side by side leave no aisle between them.
STORE = [abox(20 + k, 4 * k, 0, 4 * k + 3.9, 2, u"Shelving", "store") for k in range(4)] + \
        [abox(30 + k, 4 * k, 7.23, 4 * k + 3.9, 11.33, u"Shelving", "store") for k in range(4)] + \
        [abox(40 + k, 4 * k, 16.56, 4 * k + 3.9, 18.56, u"Shelving", "store") for k in range(4)]
sd = PL.aisle_dims(STORE, "lean_aisles")
check(len(sd) == 1 and sd[0].note == u"CLEAR TYP." and abs(sd[0].at_u[1] - sd[0].at_u[0] - 5.23) < 1e-9 and
      len(sd[0].counted) == 2,
      "aisles: one dimension per walkway however many units line it; equal aisles between the same things once, TYP.")
# A kitchen line: three pieces of different depth face a counter across the aisle. The clear width is the narrowest.
KIT = [abox(50, 0, 0, 3, 2.5, u"Range", "kit"), abox(51, 3.1, 0, 6, 3.0, u"Fryer", "kit"),
       abox(52, 6.1, 0, 9, 2.0, u"Table", "kit"), abox(53, 0, 6.5, 9, 9, u"Counter", "kit")]
kd = PL.aisle_dims(KIT, "lean_aisles")
check(len(kd) == 1 and kd[0].at_u == [3.0, 6.5] and kd[0].refs[0][1] == 51,
      "aisles: a walkway lined by pieces of different depth is dimensioned at its narrowest")
# Something standing in the strip, another room, a gap wider than an aisle: no dimension.
check([d.at_u for d in PL.aisle_dims([abox(60, 0, 0, 4, 2), abox(61, 0, 8, 4, 10), abox(62, 1, 4, 3, 5.5)], "x")]
      == [[2, 4], [5.5, 8]] and
      PL.aisle_dims([abox(63, 0, 0, 4, 2, room="a"), abox(64, 0, 8, 4, 10, room="b")], "x") == [] and
      PL.aisle_dims([abox(65, 0, 0, 4, 2), abox(66, 0, 40, 4, 42)], "x") == [],
      "aisles: measured to what stands in the way; never across rooms; a gap over 25 ft is not an aisle")

# --- loose furniture: rows / arrays and large pieces only (decided 2026-12-11) -----------------------------------
def loose(i, label, cat="OST_Furniture", size=None, row=False):
    x = li(i, (5, 5), label)
    x.cat, x.size = cat, size
    if row:
        x.row = LN.Row([(5 + 5 * k, 5) for k in range(4)], 5.0)
    return x
check(all(LN.why_not(loose(480 + k, lab, cat), "furniture") == LN.WHY_LOOSE for k, (lab, cat) in enumerate([
          (u"F0535 - Cart, Utility(2)", "OST_SpecialityEquipment"), (u"Recycle Bin-Square", "OST_SpecialityEquipment"),
          (u"Bar Stool", "OST_Furniture"), (u"Chair-Stacking", "OST_Furniture"),
          (u"rhsd-5 inch casters", "OST_SpecialityEquipment")])),
      "loose: carts, bins, stools, chairs and anything on casters are never set out")
check(LN.importance(loose(486, u"Side Table", size=2.0), "furniture") == 0 and
      LN.importance(loose(487, u"Parametric Banquet Seating 10", size=14.0), "furniture") == 1 and
      LN.importance(loose(488, u"Side Table", size=None), "furniture") == 1,
      "loose: a small single piece of furniture is left to the layout; a large free-standing piece is set out")
check(LN.importance(loose(489, u"Chair Row", size=2.0, row=True), "furniture") == 1 and
      LN.importance(loose(490, u"Wire Shelving 2148C", "OST_SpecialityEquipment", size=2.0), "furniture") == 1 and
      LN.importance(loose(491, u"Cabinet Base", "OST_Casework", size=3.0), "furniture") == 1,
      "loose: a row or array is a layout whatever it is made of; fixed equipment and casework are not loose")

# --- a placed string must read what the plan has (lesson 9) ------------------------------------------------------
check(PL.value_errors([0.0, 15.2, 25.2], [15.2, 10.0]) == [] and
      PL.value_errors([0.0, 15.2, 25.2], [10.0, 15.2]) == [],
      "value check: a string that reads its planned segments passes, in either direction along the line")
ve = PL.value_errors([0.0, 15.2, 25.2], [26.83, 10.0])
check(len(ve) == 1 and ve[0][0] == 0 and abs(ve[0][1] - 15.2) < 1e-9 and abs(ve[0][2] - 26.83) < 1e-9,
      "value check: a reference on the wrong plane (26'-10\" where the plan has 15'-2\") is caught")
check(PL.value_errors([0.0, 5.0], [5.02]) == [] and PL.value_errors([0.0, 5.0], [5.02], tol=0.01) != [] and
      PL.value_errors([0.0, 5.0, 9.0], [9.0]) == [(-1, 2, 1)] and PL.value_errors(None, [1.0]) == [],
      "value check: within tolerance passes; a lost segment is an error; strings without positions are not checked")

# --- room-bounded datums -----------------------------------------------------------------------------------------
# A table in the middle room (x 10 to 20) whose west side is a curved wall the engine does not read: its room's
# walls are the east partition 331 and the long walls. The partition 330 and the box's west wall 73 bound other
# rooms (pretend 330 is absent): the table must be measured from 331, never across into the next room.
rb = li(800, (13, 9), u"Banquet table")
rb.room_walls = {331, 71, 72}
rbp = LN.plan([w for w in ROOMS if w.id != 330], [], [], [rb], "lean", 48, R.paper_to_model, purpose="furniture")
ew_rb = [d for d in rbp["dims"] if any(r[0] == "item" and r[2] == "LR" for r in d.refs)]
check(ew_rb and all(r[1] in (331, 800) for d in ew_rb for r in d.refs),
      "furniture plan: the string hangs from a wall of the table's own room, not one beyond its edge")

# --- dimensions already in the view ------------------------------------------------------------------------------
# The two rows again, with the row centrelines already chained by a dimension in the view (measured along y): no
# second chain across, the ends along the rows still planned. A note already giving the spacing: no O.C. text.
rg = LN.plan(BOX, [], [], [row_item(700, 6.0), row_item(701, 14.0)], "lean", 48, R.paper_to_model,
             purpose="furniture", given=[(72, (0.0, 1.0)), (700, (0.0, 1.0)), (701, (0.0, 1.0))], oc_noted=True)
check(not any(r[0] == "arr" and r[2] == "row" for d in rg["dims"] for r in d.refs) and
      rg["metrics"]["already"] == 2 and not rg["unlocated"],
      "rows an existing dimension already measures across are located: no second chain")
check(any(r[0] == "arr" and r[2] in ("lo", "hi") for d in rg["dims"] for r in d.refs) and
      all(not d.oc for d in rg["dims"]),
      "along the rows still planned; no O.C. text where a note already gives the spacing")

# Two counters in line (both at x 8): the first run measures the wall to one, the other is aligned with it. A
# second run, with only the measured one referenced by the view's dimensions, adds nothing (Revit run
# 2026-12-11: it added a string to the second counter).
al1 = LN.plan(BOX, [], [], [li(810, (8, 6), u"Counter Top"), li(811, (8, 13), u"Counter Top")], "lean", 48,
              R.paper_to_model, purpose="furniture")
gv_ = [(r[1], PL.unit((d.b[0] - d.a[0], d.b[1] - d.a[1]))) for d in al1["dims"] for r in d.refs]
al2 = LN.plan(BOX, [], [], [li(810, (8, 6), u"Counter Top"), li(811, (8, 13), u"Counter Top")], "lean", 48,
              R.paper_to_model, purpose="furniture", given=gv_)
check(al1["dims"] and not al2["dims"] and not al2["unlocated"],
      "a second run adds nothing for an item aligned with one the view's dimensions already measure")

# --- items without centre planes --------------------------------------------------------------------------------
# An L countertop (outline x 2..10, y 1..8, origin at its inside corner) with no centre planes: measured at its
# near face both ways, never at its origin.
lc = li(900, (4.0, 3.0), u"Countertop - L Shape")
lc.no_center = ("LR", "FB")
lc.box = [(2, 1), (10, 1), (10, 3), (4, 3), (4, 8), (2, 8)]
lp = LN.plan(BOX, [], [], [lc], "lean", 48, R.paper_to_model, purpose="furniture")
fr = [r for d in lp["dims"] for r in d.refs if r[1] == 900]
check(not lp["unlocated"] and fr and all(r[0] == "face" for r in fr) and
      set(round(r[3], 3) for r in fr) <= {2.0, 10.0, 1.0, 8.0},
      "an item with no centre planes is measured at the face of its outline, both ways")

# An item 1 ft inside the box's south wall (exterior): in a furniture plan measured from the wall's inside face.
xi = li(901, (15.0, 1.5), u"Countertop")
xp = LN.plan(BOX, [], [], [xi], "lean", 48, R.paper_to_model, purpose="furniture")
ns = [d for d in xp["dims"] if any(r[1] == 901 and r[2] == "FB" for r in d.refs)]
check(ns and any(r[0] == "wall" and r[2] == "int" for r in ns[0].refs),
      "furniture plan: an exterior wall's inside face is the datum, not its outside face")

# --- openings: edges in enlarged plans, centres at small scale ---------------------------------------------------
# A 3 ft door in partition 330 (x = 10), centred at y = 12. At 1/4" (enlarged) it is set out by its two edges,
# y 10.5 and 13.5, in one string from a wall; at 1/8" by its centre.
DO = [PL.Opening(950, 330, (10, 12), 3.0, bx=(0, 1))]
ed = LN.plan(ROOMS, [], DO, [], "lean", 48, R.paper_to_model, purpose="enlarged")
er = [r for d in ed["dims"] for r in d.refs if r[0] == "open"]
check(sorted(r[2] for r in er) == ["L", "R"] and len(set(id(d) for d in ed["dims"] for r in d.refs
                                                          if r[0] == "open")) == 1 and not ed["unlocated"],
      "enlarged plan: an opening by both its edges in one string (where it starts, how wide)")
ec = LN.plan(ROOMS, [], DO, [], "lean", 96, R.paper_to_model, purpose="construction")
check([r[2] for d in ec["dims"] for r in d.refs if r[0] == "open"] == ["C"],
      "1/8\" construction plan: the opening by its centre")

# --- dimension text placement (textfit) ------------------------------------------------------------------------
from autodim import textfit as TF
# A horizontal dim's text (3 ft wide, 1 ft high) centred at (10, 1) over its line y = 0, segment 0..20 wide;
# a tag box sits right on it. It slides along its segment and stays between the witness lines.
t1 = TF.Text("a", (10.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-10.0, 10.0), 0)
mv, st = TF.arrange([t1], [(8.0, 0.5, 12.0, 1.5)], gap=0.1)
nb = t1.box(mv.get("a"))
check("a" in mv and not st and not TF.overlap(nb, (8.0, 0.5, 12.0, 1.5), 0.1) and 0.0 <= nb[0] and nb[2] <= 20.0,
      "text on a tag slides along its segment, between its witness lines")
# A 2 ft segment (too short to slide) whose text sits on a parallel string's line: it moves to the other side.
t2 = TF.Text("b", (1.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-1.0, 1.0), 0)
mv2, st2 = TF.arrange([t2], [TF.line_box((-5.0, 1.2), (20.0, 1.2), 0.05)])
check(mv2.get("b") == (1.0, 2.0) and not st2, "text on another string's line: offset first, one text height off")
# Crowded near the segment (offset and aside blocked): the nearest clear spot, never far along the string
t3 = TF.Text("c", (1.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-1.0, 1.0), 0)
blk = [(-0.5, 1.6, 2.5, 2.6), (2.1, 0.4, 5.0, 1.6), (-3.0, 0.4, -0.1, 1.6)]
mv3, st3 = TF.arrange([t3], blk, soft=[(-20.0, -3.0, 20.0, -0.2)])
c3 = mv3.get("c")
check(c3 is not None and abs(c3[0] - 1.0) <= 3.0 + 1e-9 and not st3,
      "offset and aside blocked: the other side of the line, even on a wall, rather than far along the string")
# a soft obstacle (wall) on the spot only: pulled aside by its own width, not further
t4 = TF.Text("d", (1.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-1.0, 1.0), 0)
mv4, _s4 = TF.arrange([t4], [], gap=0.0, soft=[(-0.4, 0.4, 2.4, 3.0)])
check(mv4.get("d") is not None and abs(mv4["d"][0] - 1.0) <= 3.0 + 1e-9,
      "text on a wall: moved within one label width")
# Two texts at the same spot: the first keeps it, the second moves clear.
t3 = TF.Text("c", (5.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-1.5, 1.5), 1)
t4 = TF.Text("d", (5.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-1.5, 1.5), 1)
mv3, st3 = TF.arrange([t3, t4], [])
check("c" not in mv3 and "d" in mv3 and not TF.overlap(t3.box(), t4.box(mv3["d"])),
      "two texts on one spot: the first stays, the second moves clear")

# Two texts of one string (same owner) on one spot: still kept apart; their own line does not block them.
t5 = TF.Text("e", (5.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-1.5, 1.5), 0, owner=9)
t6 = TF.Text("f", (5.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-1.5, 1.5), 0, owner=9)
mv5, st5 = TF.arrange([t5, t6], [(TF.line_box((0.0, 0.0), (10.0, 0.0), 0.02), 9)])
check("e" not in mv5 and "f" in mv5 and not TF.overlap(t5.box(), t6.box(mv5["f"])),
      "texts of one string are kept apart; the string's own line does not count against them")
# a wall under the text: moved clear of it; boxed in by walls on every side: stays clear of text, reported on model
t7 = TF.Text("g", (5.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-5.0, 5.0), 0)
rep = {}
mv7, st7 = TF.arrange([t7], [], soft=[(0.0, 0.8, 10.0, 1.2)], report=rep)
check("g" in mv7 and not TF.overlap(t7.box(mv7["g"]), (0.0, 0.8, 10.0, 1.2)) and not rep["on_model"],
      "dimension text moves off a wall line when it can")
t8 = TF.Text("h", (5.0, 1.0), (1.0, 0.0), (0.0, 1.0), 3.0, 1.0, 1.0, (-1.5, 1.5), 0)
rep8 = {}
mv8, st8 = TF.arrange([t8], [(3.0, 2.2, 7.0, 3.0)], soft=[(-50.0, -50.0, 50.0, 50.0)], report=rep8)
check(not st8 and rep8["on_model"] == ["h"] and not TF.overlap(t8.box(mv8.get("h", t8.c)), (3.0, 2.2, 7.0, 3.0)),
      "with no spot clear of the model, text still keeps clear of other text and says it sits on the model")

# --- clean up annotations (tidy) -------------------------------------------------------------------------------
from autodim import tidy as TD
# three horizontal strings over the same stretch, elements below (side -1), 0.1 and 0.3 apart; spacing 1.0
sa = TD.Str("a", (1.0, 0.0), 1.0, 0.0, 10.0, side=-1)
sb = TD.Str("b", (1.0, 0.0), 1.1, 2.0, 8.0, side=-1)
sc = TD.Str("c", (-1.0, 0.0), -1.4, -9.0, -3.0, side=1)     # drawn the other way: n points down, elements below
sd = TD.Str("d", (1.0, 0.0), 1.2, 20.0, 30.0, side=-1)      # another stretch: stays
sh = TD.respace([sa, sb, sc, sd], 1.0)
check("a" not in sh and abs(sh.get("b", 0) - 0.9) < 1e-6 and abs(sh.get("c", 0) - (-1.6)) < 1e-6 and "d" not in sh,
      "parallel strings over a common stretch are stacked a spacing apart, outward from what they measure")
sp = TD.Str("p", (1.0, 0.0), 1.05, 0.0, 10.0, side=-1, movable=False)
sh2 = TD.respace([TD.Str("z", (1.0, 0.0), 0.9, 0.0, 10.0, side=-1, movable=False), sp], 1.0)
check(not sh2, "a pinned string never moves")
sh3 = TD.respace([TD.Str("p", (1.0, 0.0), 1.0, 0.0, 10.0, side=-1, movable=False),
                  TD.Str("q", (1.0, 0.0), 1.2, 0.0, 10.0, side=-1)], 1.0)
check(abs(sh3.get("q", 0) - 0.8) < 1e-6 and "p" not in sh3, "a string next to a pinned one moves out from it")
# a tag on a dimension line moves to the nearest clear spot; one clear of everything stays
s1 = TD.Str("s", (1.0, 0.0), 0.0, 0.0, 10.0, side=-1, h=0.5)
tag = TD.Annot(7, (4.0, -0.3, 6.0, 0.3))
free = TD.Annot(8, (4.0, 5.0, 6.0, 5.6))
r = TD.plan([s1], [tag, free], spacing=1.0, gap=0.05, step=0.25, reach=3.0, soft_reach=0.5)
nb = TD._move_box(tag.box, r["annots"].get(7, (0, 0)))
check(7 in r["annots"] and 8 not in r["annots"] and not TF.overlap(nb, s1.line_box(), 0.05) and r["after"] < r["before"],
      "a tag on a dimension line moves to the nearest clear spot; one in the clear stays")
r2 = TD.plan([s1], [tag], spacing=1.0, gap=0.05, step=0.25, reach=3.0, only={8})
check(not r2["annots"], "with a selection, only the selected move")

# --- tags: what each view must tag, what is missing --------------------------------------------------------------
from autodim import tags as TG
check("tag_doors" in TG.default_rules(R.ARCH, R.CONSTRUCTION) and "tag_furniture" not in TG.default_rules(R.ARCH, R.CONSTRUCTION)
      and "tag_specialty" in TG.default_rules(R.ARCH, R.RESTROOM) and "tag_ceilings" in TG.default_rules(R.ARCH, R.RCP)
      and "tag_beams" in TG.default_rules(R.STRUCT, R.CONSTRUCTION),
      "tag rules start on by discipline and plan purpose (restroom accessories are tagged, not dimensioned)")
rd = TG.RULE_BY_KEY["tag_doors"]
dts = [TG.Target(1, "tag_doors", (0, 0), tagged=True), TG.Target(2, "tag_doors", (5, 0)), TG.Target(3, "tag_doors", (9, 0))]
todo, miss, done = TG.needed(rd, dts)
check([t.eid for t in todo] == [2, 3] and miss == 2 and done == 1, "each: every untagged element is missing")
rw = TG.RULE_BY_KEY["tag_walls"]
wts = [TG.Target(10, "tag_walls", (0, 0), type_id="A", rooms=("r1", "r2")),
       TG.Target(11, "tag_walls", (0, 0), type_id="A", rooms=("r1",)),
       TG.Target(12, "tag_walls", (0, 0), type_id="A", rooms=("r3",), tagged=True),
       TG.Target(13, "tag_walls", (0, 0), type_id="B", rooms=("r1",)),
       TG.Target(14, "tag_walls", (0, 0), type_id="A", rooms=("r3",))]
todo, miss, done = TG.needed(rw, wts)
check(sorted((t.eid, t.tag_room) for t in todo) == [(10, "r1"), (10, "r2"), (13, "r1")] and miss == 3 and done == 1,
      "wall types: one tag per type in each room, on that room's side; a room already tagged needs no more")
rf = TG.RULE_BY_KEY["tag_plumbing_fix"]
wcs = [TG.Target(20 + k, "tag_plumbing_fix", (k * 3.0, 0.0), type_id="WC", rooms=("men",)) for k in range(5)]
wcs.append(TG.Target(30, "tag_plumbing_fix", (21.0, 0.0), type_id="WC", rooms=("men",)))      # 9' past the row
wcs.append(TG.Target(31, "tag_plumbing_fix", (3.0, 9.0), type_id="LAV", rooms=("men",)))
wcs.append(TG.Target(32, "tag_plumbing_fix", (0.0, 0.0), type_id="WC", rooms=("women",)))
todo, miss, done = TG.needed(rf, wcs)
check(sorted(len(t.members) for t in todo) == [0, 0, 0, 5] and miss == 4,
      "a row of identical fixtures in one room gets one TYP. tag; one far along, another type or room does not")
wcs[2].tagged = True
todo, miss, done = TG.needed(rf, wcs)
check(miss == 3 and done == 1, "a row with one tag already is covered")
own = (0.0, 0.0, 2.0, 2.0)
tbox = (0.5, 0.75, 1.5, 1.25)                     # the tag on its element
mv = TG.beside(tbox, own, [], [], 0.1, 0.1, 10)
nb = (tbox[0] + mv[0], tbox[1] + mv[1], tbox[2] + mv[0], tbox[3] + mv[1])
check(nb[0] >= own[2] and abs(mv[2] - 0.1) < 1e-9, "a fixture tag goes just beside its element (right first)")
mv = TG.beside(tbox, own, [(2.0, -1.0, 4.0, 3.0)], [(-2.0, -1.0, 0.0, 3.0)], 0.1, 0.1, 10)
nb = (tbox[0] + mv[0], tbox[1] + mv[1], tbox[2] + mv[0], tbox[3] + mv[1])
check(nb[1] >= own[3] and nb[0] >= -0.01 and nb[2] <= 2.01,
      "right taken by a dimension, left a wall: the tag goes above, not on the wall")
mv = TG.beside(tbox, own, [], [], 0.1, 0.1, 10, region=(-5.0, -5.0, 2.5, 2.5))
nb = (tbox[0] + mv[0], tbox[1] + mv[1], tbox[2] + mv[0], tbox[3] + mv[1])
check(nb[2] <= 2.5 and nb[3] <= 2.5, "the tag stays inside the view's crop")
pl = TG.plan([rd], {"tag_doors": dts}, skip={3})
check([t.eid for t in pl["tag_doors"][0]] == [2], "a missing tag the user leaves out is not placed")

# --- tag placement: candidates scored, chosen together (placer) ------------------------------------------------
from autodim import placer as PL
SC = 48                                   # 1/4" = 1'-0": 1 paper inch = 4 ft
ft = lambda i: i / 12.0 * SC
TW, TH = ft(0.3), ft(0.12)                # a tag 0.3" x 0.12"
fix = PL.Anchor(1, (0.0, 0.0, 1.0, 1.0), kind="fix")
pz = PL.Placer(SC)
got, left = pz.place([PL.Label(1, TW, TH, [fix])])
c = got[1]
check(c.box[0] >= 1.0 and not c.leader and abs(pz.inch(c.dist) - 1.0 / 32) < 1e-6,
      "placer: an unhindered tag sits just right of its element, no leader")
room = [[(-3.0, -2.0), (1.0, -2.0), (1.0, 3.0), (-3.0, 3.0)]]          # the room ends at the element's right side
fixr = PL.Anchor(1, (0.0, 0.0, 1.0, 1.0), room=room, kind="fix")
got, left = PL.Placer(SC).place([PL.Label(1, TW, TH, [fixr])])
check(got[1].box[2] <= 1.0 + 1e-9, "placer: the tag stays in its element's room")
ink = PL.Ink(ft(1.0 / 32))
for k in range(5):                                                      # lines through the right-hand spots
    ink.add_segment((1.0 + k * 0.3, -1.0), (1.0 + k * 0.3, 2.0))
got, left = PL.Placer(SC, ink=ink).place([PL.Label(1, TW, TH, [fix])])
check(got[1].box[2] <= 1.0 + 1e-9 or got[1].box[1] >= 1.0 or got[1].box[3] <= 0.0,
      "placer: a spot clear of linework beats one with lines through it, at the same distance")
hard = [(1.0, -3.0, 1.0 + ft(0.3), 4.0), (-ft(0.3), -3.0, 0.0, 4.0), (-3.0, 1.0, 4.0, 1.0 + ft(0.3)),
        (-3.0, -ft(0.3), 4.0, 0.0)]                                      # a 0.3" band of text all round
got, left = PL.Placer(SC, lines=hard).place([PL.Label(1, TW, TH, [fix])])
check(1 in got and got[1].leader, "placer: boxed in by dimension lines, the tag goes past them on a leader")
got, left = PL.Placer(SC, hard=hard).place([PL.Label(1, TW, TH, [fix])])
check(left == [1], "placer: boxed in by text: no leader through text, no far spot -> left for a hand")
a2 = PL.Anchor(2, (1.0 + ft(0.05), 0.0, 2.0, 1.0), kind="fix")
labs = [PL.Label(1, TW, TH, [fix]), PL.Label(2, TW, TH, [a2])]
got, left = PL.Placer(SC, kinds={"fix": [fix.box, a2.box]}).place(labs)
b1, b2 = got[1].box, got[2].box
check(not left and not PL.overlap(b1, b2) and PL.gap_between(b1, fix.box) <= PL.gap_between(b1, a2.box) + 1e-9
      and PL.gap_between(b2, a2.box) <= PL.gap_between(b2, fix.box) + 1e-9,
      "placer: two close elements: both tagged, apart, each tag nearer its own element")
wall_room = [[(-5.0, -5.0), (5.0, -5.0), (5.0, 1.5), (-5.0, 1.5)]]
far = PL.Anchor(3, (0.0, 0.0, 1.0, 1.0), room=wall_room)
c = PL.Placer(SC, hard=hard).candidates(PL.Label(3, TW, TH, [far]))
check(all(PL.in_room(((x.box[0] + x.box[2]) / 2, (x.box[1] + x.box[3]) / 2), wall_room) for x in c),
      "placer: no candidate outside the room")
row = [PL.Anchor(10 + k, (k * 3.0, 0.0, k * 3.0 + 1.0, 1.0), kind="fix") for k in range(3)]
blocked = [(-1.0, -3.0, 4.5, 4.0)]                                       # text over the first two
got, left = PL.Placer(SC, hard=blocked).place([PL.Label(9, TW, TH, row)])
check(got[9].anchor.eid == 12, "placer: a TYP. row's tag goes on the member with room for it")

cur = (1.0 + ft(0.1), 0.2, 1.0 + ft(0.1) + TW, 0.2 + TH)                  # already 0.1" right of it
got, left = PL.Placer(SC).place([PL.Label(1, TW, TH, [fix], current=(cur, False))])
check(got[1].box == cur, "placer (Clean Up): a tag already in a good spot stays")
cur = (5.0, 5.0, 5.0 + TW, 5.0 + TH)                                       # far off
got, left = PL.Placer(SC).place([PL.Label(1, TW, TH, [fix], current=(cur, True))])
check(got[1].box != cur and PL.gap_between(got[1].box, fix.box) <= ft(0.5),
      "placer (Clean Up): a tag too far from its element comes back near it")

# a narrow gap between two stall partitions (lines on the ink grid): the wide tag + TYP. block does not fit beside,
# the stacked one does
ink2 = PL.Ink(ft(1.0 / 32))
stall = PL.Anchor(1, (0.0, 0.0, 0.4, 0.4), kind="acc")
for x in (-0.5, 0.9):
    ink2.add_segment((x, -3.0), (x, 3.0))
ink2.add_segment((-3.0, 1.0), (3.0, 1.0))
ink2.add_segment((-3.0, -0.6), (3.0, -0.6))
shapes = PL.typ_shapes(ft(0.3), ft(0.12), ft(0.25), ft(0.1), ft(1.0 / 32))
lab = PL.Label(1, shapes[0][0], shapes[0][1], [stall], shapes=shapes)
got, left = PL.Placer(SC, ink=ink2).place([lab])
check(got[1].shape == PL.BELOW and ink2.under(got[1].box) == 0,
      "placer: in a narrow stall the tag takes its TYP. under it, clear of the partitions")
t, n = PL.typ_layout(PL.BELOW, (0.0, 0.0, 1.0, 1.0), 0.6, 0.3, 0.4, 0.25, 0.05)
check(abs(t[3] - 1.0) < 1e-9 and abs(n[3] - (1.0 - 0.35)) < 1e-9 and abs((n[0] + n[2]) / 2 - 0.5) < 1e-9,
      "placer: TYP. under the tag sits centred below it")

rp = PL.Anchor(5, (3.0, 3.0, 3.0, 3.0), (3.0, 3.0), [[(0.0, 0.0), (6.0, 0.0), (6.0, 6.0), (0.0, 6.0)]])
got, left = PL.Placer(SC).place([PL.Label(5, TW, TH, [rp], leader_ok=False, inside_ok=False, on_point=True)])
check(abs((got[5].box[0] + got[5].box[2]) / 2 - 3.0) < 1e-9, "placer: a room tag stays centred on its room point")

ink3 = PL.Ink(ft(1.0 / 32))
for k in range(61):                            # linework everywhere within ~0.55" (2.2') of the element
    ink3.add_segment((-2.2, -2.2 + k * 0.09), (3.2, -2.2 + k * 0.09))
c3 = PL.Placer(SC, ink=ink3).candidates(PL.Label(1, TW, TH, [fix]))
far = [c for c in c3 if c.dist > ft(0.5) + 1e-9]
check(far and all(c.leader for c in far) and max(PL.Placer(SC).inch(c.dist) for c in far) <= 0.75 + 1e-9,
      "placer: nothing clear within 1/2\" -> leader spots out to 3/4\" are offered")
got4, _l = PL.Placer(SC).place([PL.Label(1, TW, TH, [fix])])
check(got4[1].dist <= ft(0.5) + 1e-9, "placer: with a clear spot near, the pick is within 1/2\"")
# one clear spot, two tags chosen together: the one that loses it takes a leader, not linework
ink5 = PL.Ink(ft(1.0 / 32))
for k in range(61):                            # linework all round, but one tag-sized window just above
    y = -2.2 + k * 0.09
    if 1.0 < y < 1.8:
        ink5.add_segment((-2.2, y), (-0.15, y))
        ink5.add_segment((1.15, y), (3.2, y))
    else:
        ink5.add_segment((-2.2, y), (3.2, y))
fx2 = PL.Anchor(2, (0.0, 0.0, 1.0, 1.0), None, None, "x")
got5, _l = PL.Placer(SC, ink=ink5).place([PL.Label(1, TW, TH, [fix]), PL.Label(2, TW, TH, [fx2])])
check(sorted((ink5.under(c.box), c.leader) for c in got5.values()) == [(0, False), (0, True)],
      "placer: a tag whose clear spot a neighbour takes gets a leader, not linework")

# align: short strings along one wall onto the first one's line
s1 = TD.Str(1, (1.0, 0.0), 22.0, 0.0, 10.0, side=-1)
s2 = TD.Str(2, (1.0, 0.0), 23.5, 12.0, 20.0, side=-1)
s3 = TD.Str(3, (-1.0, 0.0), -21.0, -30.0, -22.0, side=1)      # drawn the other way, at y = 21
mv, why = TD.align([s1, s2, s3], [1, 2, 3])
check(why is None and abs(mv[2][1] + 1.5) < 1e-9 and abs(mv[3][1] - 1.0) < 1e-9 and 1 not in mv,
      "align: parallel strings in a row move onto the first one's line (either drawing direction)")
mv, why = TD.align([s1, TD.Str(4, (1.0, 0.0), 24.0, 5.0, 15.0)], [1, 4])
check(not mv and why, "align: strings over the same stretch are refused (they would sit on each other)")
mv, why = TD.align([s1, TD.Str(5, (0.0, 1.0), 3.0, 0.0, 5.0)], [1, 5])
check(not mv and why, "align: strings at an angle to each other are refused")
mv, why = TD.align([s1, TD.Str(6, (1.0, 0.0), 25.0, 12.0, 20.0, movable=False)], [1, 6])
check(not mv and why, "align: a pinned string that would have to move is refused")

# a string picked by hand: two walls and a fixture between them
from autodim import planner as PN  # noqa: E402
def _pw(i, x):     # a wall along y at x, 6" thick, core 4"
    return PN.PWall(i, (x, 0.0), (x, 20.0), (1.0, 0.0), {"ext": x + 0.25, "int": x - 0.25, "core_ext": x + 1.0 / 6, "core_int": x - 1.0 / 6}, 0.5)
pw = {1: _pw(1, 0.0), 2: _pw(2, 12.0)}
pit = {9: PN.PickItem(9, (5.0, 8.0))}
d, why = PN.pick_string([("wall", 1), ("item", 9), ("wall", 2)], pw, {}, pit, 1.0)
check(why is None and [r[0] for r in d.refs] == ["wall", "item", "wall"] and
      abs(d.at_u[0] - 1.0 / 6) < 1e-9 and abs(d.at_u[-1] - (12.0 - 1.0 / 6)) < 1e-9 and d.refs[1][2] == "LR",
      "hand string: each wall at its core face toward the rest, the fixture at its centre")
check(why is None and abs(d.a[1] - 8.0) < 1e-9, "hand string: the line runs through the fixture where the walls overlap")
d2, why2 = PN.pick_string([("wall", 1), ("item", 9), ("wall", 2)], pw, {}, pit, 1.0, others=[((0.0, 8.0), (12.0, 8.0))])
check(why2 is None and abs(abs(d2.a[1] - 8.0) - 1.0) < 1e-9, "hand string: moved one gap off a parallel string on that line")
pw[3] = PN.PWall(3, (0.0, 5.0), (12.0, 5.0), (0.0, 1.0), {"ext": 0.25, "int": -0.25, "core_ext": 0.1, "core_int": -0.1}, 0.5)
d3, why3 = PN.pick_string([("wall", 1), ("wall", 3)], pw, {}, pit, 1.0)
check(d3 is None and why3, "hand string: walls at an angle to each other are refused")
d4, why4 = PN.pick_string([("wall", 1)], pw, {}, pit, 1.0)
check(d4 is None and why4, "hand string: one pick is not a string")

# elevations: what is missing, dimensioned in the view's frame (x across, y up)
from autodim import coverage as CVf  # noqa: E402
from autodim import planner as PNf  # noqa: E402
lv1 = PNf.GridLine(101, (-10.0, 0.0), (40.0, 0.0), name=u"L1")
lv2 = PNf.GridLine(102, (-10.0, 12.0), (40.0, 12.0), name=u"L2")
g1 = PNf.GridLine(201, (0.0, -2.0), (0.0, 20.0), name=u"1")
door = CVf.CItem(7, "elev_openings", (5.0, 3.5), [(1.0, 0.0), (0.0, 1.0)], u"Door", "edge", [(4.5, 7.5), (0.0, 7.0)])
gb = CVf.CItem(8, "accessory_heights", (12.0, 3.0), [(0.0, 1.0)], u"Grab bar", "edge", [(2.75, 3.25)])
rs_ = CVf.check([door, gb], [], (), (), 1.0 / 256)
fd, fnone = CVf.suggest_frame(rs_, [lv1, lv2, g1], 0.5)
ups = [d for d in fd if d.u == (0.0, 1.0)]
acr = [d for d in fd if d.u == (1.0, 0.0)]
dgb = [d for d in ups if any(r[1] == 8 for r in d.refs)]
check(len(dgb) == 1 and dgb[0].at_u == [0.0, 2.75] and dgb[0].refs[0] == ("grid", 101),
      "elevation: a grab bar's mounting height runs from the level below to its bottom edge")
ddo = [d for d in ups if any(r[1] == 7 for r in d.refs)]
check(len(ddo) == 1 and ddo[0].at_u == [0.0, 7.0] and abs(ddo[0].a[0] - 8.0) < 1e-9,
      "elevation: a door's height from the level (sill on it, so its head), the string beside it")
check(len(acr) == 1 and acr[0].refs[0] == ("grid", 201) and acr[0].at_u == [0.0, 4.5] and abs(acr[0].a[1] + 0.5) < 1e-9,
      "elevation: a door located across from the nearest grid to its nearer edge, the string below it")
check(not fnone, "elevation: every missing item got a string")
fd2, fnone2 = CVf.suggest_frame(rs_, [lv1, lv2], 0.5)
check(not [d for d in fd2 if d.u == (1.0, 0.0)], "elevation: no grid, no string across (only the heights)")

# elevations planned like plans (elev.plan)
from autodim import elev as EL  # noqa: E402
L0 = PNf.GridLine(1, (-5.0, 0.0), (40.0, 0.0)); L1 = PNf.GridLine(2, (-5.0, 12.0), (40.0, 12.0))
L2 = PNf.GridLine(3, (-5.0, 24.0), (40.0, 24.0))
G1 = PNf.GridLine(11, (0.0, -2.0), (0.0, 30.0)); G2 = PNf.GridLine(12, (30.0, -2.0), (30.0, 30.0))
its = [{"id": 21, "req": "elev_openings", "kind": "opening", "box": (4.0, 3.0, 6.0, 6.5), "type": 5},
       {"id": 22, "req": "elev_openings", "kind": "opening", "box": (10.0, 3.0, 12.0, 6.5), "type": 5},
       {"id": 23, "req": "elev_openings", "kind": "opening", "box": (16.0, 0.0, 19.0, 7.0), "type": 6},
       {"id": 24, "req": "accessory_heights", "kind": "mount", "box": (22.0, 2.75, 24.0, 3.25), "type": 7}]
ed, en = EL.plan([L0, L1, L2], [G1, G2], its, (0.0, 0.0, 30.0, 24.0), 1.0, 0.5)
by = {}
for d in ed:
    by.setdefault(d.rule_key, []).append(d)
check(len(by.get("elev_levels", [])) == 1 and by["elev_levels"][0].at_u == [0.0, 12.0, 24.0] and
      abs(by["elev_levels"][0].a[0] - 31.0) < 1e-9 and len(by.get("elev_overall", [])) == 1,
      "elevation plan: level chain at the right, and the overall height for three levels")
op = by.get("elev_openings", [])
check(len(op) == 2 and op[0].at_u == [0.0, 3.0, 6.5] and op[0].note == u"TYP." and op[1].at_u == [0.0, 7.0]
      and not op[1].note, "elevation plan: one sill / head string per window type, TYP. for repeats; a door: its head")
check(len(by.get("elev_heights", [])) == 1 and by["elev_heights"][0].at_u == [0.0, 2.75],
      "elevation plan: a grab bar's mounting height from the level below")
ac = by.get("elev_across", [])
check(len(ac) == 1 and ac[0].at_u == [0.0, 4.0, 6.0, 10.0, 12.0, 16.0, 19.0, 30.0] and abs(ac[0].a[1] + 1.0) < 1e-9
      and len(by.get("elev_grids", [])) == 1, "elevation plan: grids and opening sides along the bottom, grids overall below")
its_t = [dict(i, typ=(i["type"] == 5)) for i in its]
ed3, _n3 = EL.plan([L0, L1, L2], [G1, G2], its_t, (0.0, 0.0, 30.0, 24.0), 1.0, 0.5)
check([d.at_u for d in ed3 if d.rule_key == "elev_openings"] == [[0.0, 7.0]],
      "elevation plan: a type already given TYP. in the view gets no height string again")
ed2, en2 = EL.plan([], [], its, (0.0, 0.0, 30.0, 24.0), 1.0, 0.5)
check(en2 and not [d for d in ed2 if d.u == (0.0, 1.0)], "elevation plan: no levels, no heights (and a note)")

# --- restroom plans ----------------------------------------------------------------------------------------------
check(R.view_purpose(False, u"ENLARGED PLAN - W/C") == R.RESTROOM and
      R.view_purpose(False, u"ENLARGED EQUIPMENT PLAN - LEVEL 01 - WC") == R.FURNITURE and
      R.view_purpose(False, u"ENLARGED DIMENSION PLAN - LEVEL 01 - AREA A") == R.ENLARGED_DIM,
      "restroom plans are told by name (W/C, RESTROOM, TOILET); equipment and dimension plans keep theirs")
acc = [li(960 + k, (5.0, 5.0), lab) for k, lab in enumerate((u"Grab Bar - Horizontal 36\"", u"Recycle Bin-Square",
                                                            u"EGL_Open_Wire_Shelving", u"Paper Towel Dispenser",
                                                            u"Mirror 24x36"))]
fx = [li(970, (5.0, 5.0), u"Toilet_Universal-Floor_Mount"), li(971, (5.0, 5.0), u"Lavatory - Wall Mounted"),
      li(972, (5.0, 5.0), u"Low_Consumption_Washout_Urinal")]
check(all(LN.importance(x, "restroom") == 0 for x in acc) and all(LN.importance(x, "restroom") > 1 for x in fx)
      and all(LN.importance(x, "construction") == 1 for x in acc),
      "restroom plan: fixtures lead, accessories (grab bars, bins, shelving, dispensers, mirrors) are left out")
# A WC and a bench on one line (x = 15) in the box: the bench may be counted by the WC, never the WC by the bench.
wc = li(980, (15.0, 4.0), u"Toilet_Universal-Floor_Mount")
bn = li(981, (15.0, 12.0), u"Bench")
rr = LN.plan(BOX, [], [], [bn, wc], "lean", 48, R.paper_to_model, purpose="restroom")
ew = [d for d in rr["dims"] if any(r[2] == "LR" for r in d.refs if r[0] == "item")]
check(any(r[1] == 980 for d in ew for r in d.refs) and not any(980 in d.counted for d in ew),
      "restroom plan: a WC is dimensioned itself, not located by lining up with a lesser item")
check(not rr["unlocated"] and all(r[0] != "grid" for d in rr["dims"] for r in d.refs) and
      all(r[2] in ("int", "ext") for d in rr["dims"] for r in d.refs if r[0] == "wall"),
      "restroom plan: measured from the walls' finished faces")

print("")
# discipline from the view name: whole-word starts only
check(R.detect_discipline("Architectural", u"", u"CONSTRUCTION PLAN - LEVEL 01") == (R.ARCH, False),
      "CONSTRUCTION is not structural")
check(R.detect_discipline("Architectural", u"", u"FRAMING PLAN - LEVEL 02")[0] == R.STRUCT, "FRAMING is structural")
check(R.detect_discipline("Architectural", u"", u"STRUCTURAL PLAN")[0] == R.STRUCT, "STRUCTURAL is structural")
check(R.detect_discipline("Architectural", u"", u"SELECTIVE DEMO PLAN")[0] == R.ARCH, "SELECTIVE is not electrical")
check(R.detect_discipline("Coordination", u"", u"* Work - Level 01 Power")[0] == R.ELEC, "a Power view is electrical")
check(R.detect_discipline("Architectural", u"", u"FLOOR PLAN - P-101")[0] == R.PLUMB, "a P- sheet prefix is plumbing")

# Clean Up: strings facing each other / unknown side, too close, pushed apart
fa = TD.Str("fa", (1.0, 0.0), 1.0, 0.0, 20.0, side=1)      # elements above
fb = TD.Str("fb", (1.0, 0.0), 1.05, 2.0, 18.0, side=-1)    # elements below, 0.05' away
fc = TD.Str("fc", (1.0, 0.0), 1.0, 20.0, 30.0, side=0)     # end to end with fa on the same line: stays
fd = TD.Str("fd", (1.0, 0.0), 3.0, 0.0, 10.0, side=0)      # unknown side, far: stays
sh = TD.separate([fa, fb, fc, fd], TD.respace([fa, fb, fc, fd], 0.5), 0.5)
ka, kb = fa.pos + sh.get("fa", 0.0), fb.pos + sh.get("fb", 0.0)
check(abs(abs(kb - ka) - 0.5) < 1e-6 and abs(sh.get("fa", 0) + 0.225) < 1e-6 and abs(sh.get("fb", 0) - 0.225) < 1e-6,
      "facing strings too close: pushed apart, half each")
check("fc" not in sh and "fd" not in sh, "strings end to end, or far apart, stay")
fp = TD.Str("fp", (1.0, 0.0), 1.0, 0.0, 20.0, side=1, movable=False)
fq = TD.Str("fq", (1.0, 0.0), 1.1, 0.0, 20.0, side=0)
sh2 = TD.separate([fp, fq], {}, 0.5)
check("fp" not in sh2 and abs(sh2.get("fq", 0) - 0.4) < 1e-6, "a pinned string stays; the other takes all of it")

# Manage Annotations: room and door numbers along the street
from autodim import numbering as NB
check(NB.level_base(u"LEVEL 01") == 100 and NB.level_base(u"L2") == 200 and NB.level_base(u"Ground", 1) == 100,
      "level base number from the level name (ground floor = level 1)")
check(NB.is_street(u"CORRIDOR") and NB.is_street(u"MAIN HALL") and not NB.is_street(u"HALLOWEEN STORE")
      and not NB.is_street(u"SHALL"), "corridors found by name, at the start of a word")
check([NB.letter(k) for k in (0, 1, 7, 8, 23, 24)] == [u"A", u"B", u"H", u"J", u"Z", u"AA"], "door letters skip I and O")
# corridor west-east 0..60 x 0..6, entrance at the west end; rooms north (left walking east) and south
cor = NB.Rm(1, u"7", u"CORRIDOR", 360, (30, 3), (0, 0, 60, 6))
n1 = NB.Rm(2, u"x", u"OFFICE", 200, (10, 16), (0, 6, 20, 26))
n2 = NB.Rm(3, u"x", u"OFFICE", 200, (30, 16), (20, 6, 40, 26))
s1 = NB.Rm(4, u"x", u"STORE", 200, (10, -10), (0, -20, 20, 0))
s2 = NB.Rm(5, u"x", u"STORE", 200, (45, -10), (30, -20, 60, 0))
cl = NB.Rm(6, u"x", u"CLOSET", 40, (45, -25), (40, -30, 50, -20))     # through s2 only
far = NB.Rm(7, u"x", u"SHED", 40, (100, 100), (95, 95, 105, 105))     # no door to it
doors = [NB.Dr(10, u"", (0, 3), (None, 1), 3.0),               # entrance
         NB.Dr(11, u"", (10, 6), (2, 1), 3.0),
         NB.Dr(12, u"", (30, 6), (1, 3), 3.0),
         NB.Dr(13, u"", (10, 0), (1, 4), 3.0),
         NB.Dr(14, u"", (45, 0), (1, 5), 3.0),
         NB.Dr(15, u"", (45, -20), (5, 6), 2.5),
         NB.Dr(16, u"", (20, 16), (2, 3), 2.5),                # between two offices
         NB.Dr(17, u"", (55, -20), (None, 5), 3.0),            # s2 to outside
         NB.Dr(18, u"OLD", (35, 6), (1, 3), 3.0, new=False),   # existing: keeps its mark
         NB.Dr(19, u"", (200, 200), (None, None), 3.0)]        # no room: left alone
res = NB.plan([cor, n1, n2, s1, s2, cl, far], doors, 100)
nb = res["numbers"]
check(nb[1] == u"100" and nb[2] == u"101" and nb[3] == u"103" and nb[4] == u"102" and nb[5] == u"104"
      and nb[6] == u"106", "corridor 100; left rooms odd, right even, in walking order; a room through another follows it")
check(nb[7] == u"105", "a room no door reaches comes after, on its side")
dm = res["doors"]
check(dm.get(10) == u"100A" and dm.get(11) == u"101A" and dm.get(12) == u"103A" and dm.get(14) == u"104A"
      and dm.get(17) == u"104B" and dm.get(15) == u"106A", "main door A, the room's other doors B, C...")
check(dm.get(16) in (u"101B", u"103B"), "a door between two rooms off the street goes to one of them")
check(18 not in dm and 19 not in dm, "existing doors keep their marks; doors with no room are left alone")
res2 = NB.plan([cor, n1, n2, s1, s2, cl, far], doors, 100, existing_doors=True)
check(res2["doors"].get(18) == u"103B" or res2["doors"].get(18) == u"103C", "existing doors too, when asked")
keep = NB.plan([NB.Rm(1, u"200", u"CORRIDOR", 360, (30, 3), (0, 0, 60, 6)),
                NB.Rm(2, u"215", u"OFFICE", 200, (10, 16), (0, 6, 20, 26))], doors[:2], 200, renumber_rooms=False)
check(keep["rooms"] == {} and keep["doors"] == {10: u"200A", 11: u"215A"}, "rooms kept: doors follow their numbers")
grp = NB.plan([cor, NB.Rm(2, u"x", u"OFFICE", 200, (10, 16), (0, 6, 20, 26), movable=False)], doors[:2], 100)
check(2 not in grp["rooms"] and grp["doors"].get(11) == u"xA" and (2, u"in a group") in grp["skipped"],
      "a room in a group keeps its number; its doors follow it")

# Clean Up: section / elevation markers, wrapped notes, room between tags
from autodim import textfit as TF2
check(TF2.wrapped_lines(u"ELECTRICAL PANEL", 2.39, 0.25) == 2 and TF2.wrapped_lines(u"ELECTRICAL PANEL", 4.0, 0.25) == 1
      and TF2.wrapped_lines(u"A\nB", 9.0, 0.25) == 2, "a text note's lines: its own breaks and words wrapped at its width")
mk = TD.Str("mk", (1.0, 0.0), 1.0, 0.0, 20.0, side=-1, h=0.25)          # elements below: out is up
hd = [((8.0, 0.5, 10.0, 1.5), "head")]
sh = TD.off_marks([mk], {}, hd, 0.25, 2.0)
check(sh.get("mk", 0) > 0.5 - 1e-9 and not TF2.overlap(mk.line_box(mk.pos + sh["mk"]), hd[0][0]),
      "a string through a section head moves off it, away from what it measures")
check("mk" not in TD.off_marks([mk], {}, [((8.0, 0.5, 10.0, 1.5), "line")], 0.25, 2.0),
      "a string crossing a section line stays")
ta = TD.Annot("t1", (0.0, 0.0, 1.0, 0.5), u"tag", True, False)
tb = TD.Annot("t2", (1.08, 0.0, 2.0, 0.5), u"tag", False, False)        # 0.08 apart: clear at 1/16, not at 1/8
r1 = TD.plan([], [ta, tb], gap=0.0625, step=0.05, reach=1.0)
r2 = TD.plan([], [ta, tb], gap=0.0625, step=0.05, reach=1.0, annot_gap=0.125)
check("t1" not in r1["annots"] and "t2" not in r2["annots"] and "t1" in r2["annots"],
      "tags kept the wider annotation gap apart (the movable one moves)")
tm = TD.Annot("t3", (5.0, 5.0, 6.0, 5.5), u"tag", True, False)
r3 = TD.plan([], [tm], gap=0.0625, step=0.05, reach=1.5, marks=[((4.8, 4.8, 6.2, 5.8), "head")])
b3 = TD._move_box(tm.box, r3["annots"].get("t3", (0, 0)))
check("t3" in r3["annots"] and not TF2.overlap(b3, (4.8, 4.8, 6.2, 5.8)), "a tag on an elevation marker moves off it")

# Clean Up: an inner segment's text on a crossing string steps past its witness lines
from autodim import textfit as TF3
tx = TF3.Text(("v", 1), (0.0, 5.0), (0.0, 1.0), (-1.0, 0.0), 0.6, 0.2, 0.15, (-0.05, 0.05), end=0, owner="v")
cross = (-30.0, 4.97, 30.0, 5.03)                     # a horizontal string's line through the text
mv, st = TF3.arrange([tx], [(cross, "h")], 0.05)
nb = tx.box(mv.get(("v", 1), tx.c))
check(("v", 1) not in st and not TF3.overlap(nb, cross) and abs(nb[0] - tx.box()[0]) < 0.31,
      "a tiny inner segment's text on a crossing line steps past its witness line, on the same side")

# Wall end conditions: free ends located along the wall's run
from autodim import planner as PLW
def _pw(i, p0, p1, w, o=None, ends=None):
    d = (p1[0] - p0[0], p1[1] - p0[1])
    L = (d[0] ** 2 + d[1] ** 2) ** 0.5
    nn = (-d[1] / L, d[0] / L) if o is None else o
    mid = ((p0[0] + p1[0]) / 2.0) * nn[0] + ((p0[1] + p1[1]) / 2.0) * nn[1]
    faces = {"ext": mid + w / 2.0, "int": mid - w / 2.0, "core_ext": mid + w / 2.0, "core_int": mid - w / 2.0}
    return PLW.PWall(i, p0, p1, nn, faces, w, ends=ends)
ext = _pw("ext", (40.0, -11.56), (70.0, -11.56), 0.64)                 # exterior wall under the WC
top = _pw("top", (56.3, -3.33), (65.1, -3.33), 0.54)                   # partition above
part = _pw("part", (56.31, -11.56), (56.31, -2.85), 0.54)              # partition on the left
t1 = _pw("t1", (56.6, -11.24), (56.6, -7.45), 0.04, ends={"end0": -11.24, "end1": -7.45})   # tile, stops at door
t2 = _pw("t2", (56.6, -4.12), (56.6, -3.58), 0.04, ends={"end0": -4.12, "end1": -3.58})     # tile, past the door
fl = _pw("fl", (56.63, -11.22), (64.88, -11.22), 0.04)                 # tile on the floor-side wall
check(PLW.free_end(t1, "end1", [ext, top, part, t1, t2, fl]) and not PLW.free_end(t1, "end0", [ext, top, part, t1, t2, fl])
      and not PLW.free_end(t2, "end1", [ext, top, part, t1, t2, fl]),
      "a wall end is free unless it sits in or against another wall (joined or not)")
wd = PLW.wall_ends([ext, top, part, t1, t2, fl], "k")
mine = [d for d in wd if any(r[1] in ("t1", "t2") for r in d.refs)]
check(len(mine) == 1 and [r[1] for r in mine[0].refs] == ["fl", "t1", "t2", "top"]
      and mine[0].refs[1][2] == "end1" and mine[0].refs[2][2] == "end0",
      "an opening between two collinear walls: wall across behind, both free ends, wall across beyond")
check(abs(mine[0].a[0] - mine[0].b[0]) < 1e-9 and mine[0].a[0] > 56.6,
      "the end string runs along the wall, on the side the walls across reach into")
stub = _pw("stub", (10.0, 0.0), (10.0, 6.0), 0.4, ends={"end0": 0.0, "end1": 6.0})
base = _pw("base", (0.0, -0.2), (20.0, -0.2), 0.4)
sd = PLW.wall_ends([stub, base], "k")
check(len(sd) == 1 and [r[1] for r in sd[0].refs] == ["base", "stub"], "a stub wall: from the wall it starts on to its end")
check(PLW.wall_ends([base, _pw("b2", (0.0, 10.0), (20.0, 10.0), 0.4)], "k") == [], "walls with no end faces read: nothing")

# Wall end conditions: door / window / curtain wall openings on the line, curtain walls stop ends
pa = _pw("pa", (10.0, 0.0), (10.0, 20.0), 0.4)                       # interior partition, wall to wall
bot = _pw("bot", (0.0, -0.2), (20.0, -0.2), 0.4)
topw = _pw("topw", (0.0, 20.2), (20.0, 20.2), 0.4)
dr = PLW.Opening("d1", "pa", (10.0, 8.0), 3.0, (0.0, 1.0))
od = PLW.wall_ends([pa, bot, topw], "k", ops=[dr])
check(len(od) == 1 and [r[1] for r in od[0].refs] == ["bot", "d1", "d1", "topw"]
      and abs(od[0].refs[1][3] - 6.5) < 1e-9 and abs(od[0].refs[2][3] - 9.5) < 1e-9,
      "a door in a partition: wall across, both jambs, wall across")
extw = _pw("extw", (0.0, 30.0), (0.0, 50.0), 0.6); extw.exterior = True
check(PLW.wall_ends([extw], "k", ops=[PLW.Opening("d2", "extw", (0.0, 40.0), 3.0, (0.0, 1.0))]) == [],
      "openings in exterior walls are left to the exterior strings")
cw = _pw("cw", (56.29, -1.64), (56.29, 26.07), 0.08); cw.curtain = True
pan = _pw("pan", (56.29, -2.85), (56.29, -1.64), 0.42, ends={"end1": -1.64})
check(not PLW.free_end(pan, "end1", [pan, cw]), "a wall ending on a curtain wall is not a free end")
cw.cw_ends = {"end0": -1.64, "end1": 26.07}
cw.cw_border = 0.104
cw.cw_grids = [(-1.536 + 2.5 * k, "g%d" % k) for k in range(1, 11)]          # 11 equal bays of 2'-6"
cw.cw_ends["end1"] = -1.536 + 2.5 * 11 + 0.104
cd = [PLW.Opening("c%d" % k, "cw", (56.29, 1.0 + 2.5 * k), 2.4, (0.0, 1.0), curtain=True) for k in range(3)]
low = _pw("low", (50.0, -3.0), (60.0, -3.0), 0.4)
hi_ = _pw("hi_", (50.0, 27.0), (60.0, 27.0), 0.4)
cs = PLW.wall_ends([pan, cw, low, hi_], "k", ops=cd)
check(len(cs) == 1 and [r[1] for r in cs[0].refs] == ["low", "cw", "cw", "hi_"]
      and not getattr(cs[0], "each", None),
      "curtain wall doors: the total opening between the walls across, no bay count (no mullion slivers)")
cw.cw_grids = [(1.0, "ga"), (5.0, "gb")]                                     # unequal bays: still no grid string
cs = PLW.wall_ends([pan, cw, low, hi_], "k")
check(len(cs) == 1 and not any(r[2] == "grid" for r in cs[0].refs),
      "curtain walls and storefronts: the total opening only, no mullion grid string (decided 2026-12-11)")

mid_ = _pw("mid_", (0.0, 10.0), (20.0, 10.0), 0.4)                    # a wall across the partition's line
d_lo = PLW.Opening("dlo", "pa", (10.0, 4.0), 3.0, (0.0, 1.0))
d_hi = PLW.Opening("dhi", "pa", (10.0, 15.0), 3.0, (0.0, 1.0))
bd = PLW.wall_ends([pa, bot, topw, mid_], "k", ops=[d_lo, d_hi])
check(sorted([[r[1] for r in d.refs] for d in bd]) == [["bot", "dlo", "dlo", "mid_"], ["mid_", "dhi", "dhi", "topw"]],
      "a wall across the line splits it into bays: a string per bay, none through a wall")

# Casework to the nearest wall faces (planner.casework_dims)
cwl = _pw("cwl", (0.0, 0.0), (20.0, 0.0), 0.5)              # back wall, its +y face at y = 0.25
cwa = _pw("cwa", (0.0, 0.0), (0.0, 12.0), 0.5)              # wall across at the left, +x face at x = 0.25
cwb = _pw("cwb", (14.0, 0.0), (14.0, 12.0), 0.5)            # wall across at the right, -x face at x = 13.75
k1 = PLW.CaseItem("k1", (1.0, 0.0), (0.0, 1.0), {"x": (3.0, 6.0), "y": (0.25, 2.25)})
k2 = PLW.CaseItem("k2", (1.0, 0.0), (0.0, 1.0), {"x": (6.0, 9.0), "y": (0.25, 2.25)})
cd_ = PLW.casework_dims([k1, k2], [cwl, cwa, cwb], "k")
runs_ = [d for d in cd_ if abs(d.a[1] - d.b[1]) < 1e-9]
deps_ = [d for d in cd_ if abs(d.a[0] - d.b[0]) < 1e-9]
check(len(runs_) == 1 and [(r[0], r[1]) for r in runs_[0].refs] == [("wall", "cwa"), ("cedge", "k1"), ("cedge", "k2"), ("wall", "cwb")]
      and runs_[0].refs[1][2] == "L" and runs_[0].refs[2][2] == "R" and runs_[0].a[1] > 2.25,
      "casework run: wall across, the run's two ends (no joint), wall across; in front of the run")
check(len(deps_) == 1 and [r[1] for r in deps_[0].refs] == ["cwl", "k1"] and deps_[0].refs[1][2] == "F",
      "casework run: back wall face to its front edge")
k3 = PLW.CaseItem("k3", (1.0, 0.0), (0.0, 1.0), {"x": (5.0, 8.0), "y": (5.0, 7.0)})     # an island
fd_ = PLW.casework_dims([k3], [cwl, cwa, cwb], "k")
check(len(fd_) == 2 and sorted([r[1] for r in fd_[0].refs][0:1] + [r[1] for r in fd_[1].refs][0:1]) == ["cwa", "cwl"],
      "free-standing casework: nearest wall face to its near and far edge, along each axis")
k4 = PLW.CaseItem("k4", (1.0, 0.0), (0.0, 1.0), {"x": (0.25, 13.75), "y": (0.25, 2.25)})  # wall to wall
w2w = [d for d in PLW.casework_dims([k4], [cwl, cwa, cwb], "k") if abs(d.a[1] - d.b[1]) < 1e-9]
check(w2w == [], "casework wall to wall: no run string (nothing to locate along it)")

row_ = [PLW.CaseItem("r%d" % k, (1.0, 0.0), (0.0, 1.0), {"x": (4.0 + 2.0 * k, 6.0 + 2.0 * k), "y": (5.0, 7.0)})
        for k in range(4)]
top_ = PLW.CaseItem("top", (1.0, 0.0), (0.0, 1.0), {"x": (3.9, 12.1), "y": (4.9, 7.1)})   # countertop over them
rd_ = PLW.casework_dims(row_ + [top_], [cwl, cwa, cwb], "k")
check(len(rd_) == 2 and all(r[1] == "top" for d in rd_ for r in d.refs if r[0] == "cedge"),
      "a free-standing row of cabinets under one countertop: one unit, two strings, measured to its outer edges")

# Finish plans: tile set-out and floor finish edges (planner.tile_dims)
tw_s = _pw("tw_s", (0.0, 0.0), (20.0, 0.0), 0.5)            # +y face at 0.25
tw_w = _pw("tw_w", (0.0, 0.0), (0.0, 12.0), 0.5)            # +x face at 0.25
tw_e = _pw("tw_e", (20.0, 0.0), (20.0, 12.0), 0.5)          # -x face at 19.75
X_, Y_ = (1.0, 0.0), (0.0, 1.0)
fl_ = PLW.TileFloor("f1", [(X_, 10.0, 0.5, 1, 1), (Y_, 6.1, 0.5, -1, 0)],
                    [(X_, 0.25, "e0", 0.25, 12.0), (X_, 19.75, "e1", 0.25, 12.0),
                     (Y_, 0.25, "e2", 0.25, 19.75), (Y_, 12.0, "e3", 0.25, 19.75)])
td_ = PLW.tile_dims([fl_], [tw_s, tw_w, tw_e], "k")
tx = [d for d in td_ if any(r[0] == "tile" and r[4] == X_ for r in d.refs)]
ty = [d for d in td_ if any(r[0] == "tile" and r[4] == Y_ for r in d.refs)]
check(len(tx) == 1 and tx[0].refs[0][:2] == ("wall", "tw_w") and abs(tx[0].refs[1][3] - 0.5) < 1e-9
      and tx[0].refs[1][2] == fl_.line_index(fl_.grids[0], -19),
      "tile grid across x: from the wall face to the first full joint off it (0.25 -> 0.5)")
check(len(ty) == 1 and ty[0].refs[0][:2] == ("wall", "tw_s") and abs(ty[0].refs[1][3] - 0.6) < 1e-9,
      "tile grid across y: from the wall face to the first joint (0.25 -> 0.6)")
check(fl_.line_index(fl_.grids[0], 0) == 1 and fl_.line_index(fl_.grids[0], 1) == 5
      and fl_.line_index(fl_.grids[0], -1) == 7 and fl_.line_index(fl_.grids[1], 1) == 6,
      "pattern reference index: origin line, then 2|i| or 2|i|+1 by the step's sign")
fe_ = [d for d in td_ if any(r[0] == "fedge" for r in d.refs)]
check(len(fe_) == 1 and fe_[0].refs[0][1] == "tw_s" and fe_[0].refs[1] == ("fedge", "f1", "e3"),
      "a floor edge not under a wall (a transition): located from the nearest wall face")

fl2_ = PLW.TileFloor("f2", [], [(Y_, 12.0, "g0", 0.25, 19.75), (Y_, 19.0, "g1", 0.25, 19.75),
                                (X_, 19.65, "g2", 12.0, 19.0)])          # meets f1 at y = 12; 1" short of tw_e
td2_ = PLW.tile_dims([fl_, fl2_], [tw_s, tw_w, tw_e], "k")
check(sum(1 for d in td2_ for r in d.refs if r[0] == "fedge" and abs(d.a[1] - d.b[1]) > 1e-9 and
          abs(max(d.a[1], d.b[1]) - 12.0) < 1e-6) == 1
      and not any(r == ("fedge", "f2", "g2") for d in td2_ for r in d.refs),
      "two floors meeting: one string; an edge an inch short of a wall is at the wall")

print("{0} failure(s)".format(len(FAILS)))
sys.exit(1 if FAILS else 0)
