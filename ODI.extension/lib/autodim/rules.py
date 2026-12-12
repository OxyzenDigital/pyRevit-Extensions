# -*- coding: utf-8 -*-
"""Auto Dimension rules: what each discipline's plan gets dimensioned, and how.

The rulebook in words is docs/AutoDimension/01_Rules.md; this module is its values. Pure data and pure
Python (no Revit imports), so it runs in CPython for dev_tools/verify_autodim.py.

A RuleSet belongs to one discipline and holds an ordered list of Rule objects. A Rule applies to some
scale tiers (small / plan / enlarged) and view kinds (floor / ceiling / roof), measures to a reference
(center, edge, core, finish) and has a `kind` the engine knows how to build:

    grid_chain      grid-to-grid chain along each family of parallel grids
    grid_overall    one overall grid dimension, first grid to last
    to_grid         each element (center) to the datum / nearest parallel grid, one per direction
    exterior        the three exterior strings: 1 openings + details, 2 edges, 3 overall
    interior        partitions from the building corner datum, else nearest grid; CLEAR rooms finish to finish
    callout         enlarged plans: partitions from one side of the datum wall; CLEAR rooms finish to finish
    to_edge         equipment edge to the nearest grid, one per direction (the edge nearer the grid)
    main            pipe / duct mains, centreline to the nearest parallel grid (min_size_in and up)
    roof_edge       roofs: edge outside to outside each way; crickets also located to the nearest grid
    parapet         roof plans: parapet / coping width face to face, once per width (TYP.)
    stair           enlarged plans: each stair run's side edges and its first nosing, to the nearest grid
    shaft           enlarged plans: a shaft's wall faces, face to face each way, located to the nearest grid
    demo            demolition plans: partial demolition extents along the wall, from the nearest grid
    beam            structural framing centreline to the nearest grid; beam systems once with their spacing;
                    cantilevers from the grid to their free end
    slab_edge       slab / deck edges from the column grids, and openings in the slab
    ceiling_grid    reflected ceiling plans: each ceiling grid set out from the nearest finish wall face; lights in a
                    gridded ceiling located by tile counts as text (no strings), checked on a line / in a tile

Distances on paper are in inches and scale with the view, so a rule reads the same at 1/8" and 1/4".
Change values here, not in the engine.
"""

ARCH = "Architectural"
STRUCT = "Structural"
MECH = "Mechanical"
ELEC = "Electrical"
PLUMB = "Plumbing"

DISCIPLINES = (ARCH, STRUCT, MECH, ELEC, PLUMB)

BUILT = ("grid_chain", "grid_overall", "to_grid", "exterior", "interior", "callout", "to_edge", "main", "roof_edge",
         "parapet", "stair", "shaft", "demo", "beam", "slab_edge",
         "ceiling_grid")
PLANNED = ()

# ODI parameters that drive the rules (text / yes-no, defined in odishared.params when built).
VIEW_PARAM = "ODI Dim Rules"      # on a view: which rule set; filled in = no question asked
ROOM_CLEAR_PARAM = "ODI Dim Clear"  # on a Room: yes = dimension finish face to finish face
WALL_DATUM_PARAM = "ODI Dim Datum"  # on a wall: yes = the datum wall callouts dimension from

# Scale tiers (Revit view.Scale: 192 = 1/16", 96 = 1/8", 48 = 1/4").
SMALL, PLAN, ENLARGED = "small", "plan", "enlarged"
SMALL_ABOVE = 192   # views smaller than 1/16" (key plans) are SMALL
TIERS = (SMALL, PLAN, ENLARGED)
ALL_TIERS = TIERS
PLAN_UP = (PLAN, ENLARGED)

FLOOR, CEILING, ROOF = "floor", "ceiling", "roof"
ELEVATION, SECTION = "elevation", "section"
PLAN_KINDS = (FLOOR, CEILING, ROOF)
VIEW_KINDS = PLAN_KINDS + (ELEVATION, SECTION)

# References a dimension measures to.
CENTER, EDGE, CORE, FINISH = "center", "edge", "core", "finish"

# Rooms dimensioned finish face to finish face (egress and strict clearances), by name.
CLEAR_ROOM_WORDS = ("CORRIDOR", "EXIT", "EGRESS", "STAIR", "TOILET", "RESTROOM", "LAV", "VESTIBULE")

# Who gets the space on the sheet, first choice first. Lower entries move out of the way.
SPACE_PRIORITY = ("dimensions", "grids", "annotations")


class Rule(object):
    def __init__(self, key, kind, label, on=True, categories=(), paper_offset_in=0.0, sides="bubbles",
                 ref=CENTER, tiers=ALL_TIERS, views=(FLOOR,), rank=0, note=u"", clear=False,
                 structural_only=False, keys=(), words=(), not_keys=(), not_words=(), min_size_in=0.0):
        self.key = key
        self.kind = kind
        self.label = label
        self.on = on                          # checked by default in the picker
        self.categories = tuple(categories)   # BuiltInCategory names, for element rules
        self.paper_offset_in = paper_offset_in
        self.sides = sides                    # grid rules: "bubbles" = ends that show a bubble, "both"
        self.ref = ref                        # what the dimension measures to
        self.tiers = tuple(tiers)             # scale tiers it applies to
        self.views = tuple(views)             # view kinds it applies to
        self.rank = rank                      # exterior strings: 1 innermost ... 3 outermost
        self.note = note
        self.clear = clear                    # interior / callout: CLEAR dims across egress / clearance rooms
        self.structural_only = structural_only  # interior: only walls marked Structural
        # element rules: only items whose ODI Item Key is in keys or whose family / type name has one of words
        # (none given: every item of the categories); never those not_keys / not_words name
        self.keys = tuple(k.lower() for k in keys)
        self.words = tuple(w.upper() for w in words)
        self.not_keys = tuple(k.lower() for k in not_keys)
        self.not_words = tuple(w.upper() for w in not_words)
        self.min_size_in = min_size_in        # mains: smallest pipe diameter / duct size (inches) dimensioned

    def takes(self, item_key=u"", name=u""):
        """Does this element rule take an item with this ODI Item Key and family / type name?"""
        k = (item_key or u"").strip().lower()
        up = (name or u"").upper()
        if k in self.not_keys or any(w in up for w in self.not_words):
            return False
        if not self.keys and not self.words:
            return True
        return k in self.keys or any(w in up for w in self.words)

    @property
    def built(self):
        if self.kind == "to_grid":
            return self.ref == CENTER
        return self.kind in BUILT

    def applies(self, tier, view_kind):
        return tier in self.tiers and view_kind in self.views

    def __repr__(self):
        return "<Rule {0} {1}>".format(self.key, self.kind)


class RuleSet(object):
    def __init__(self, discipline, rules, dim_type=u"", min_gap_in=0.125, tol_ft=1.0 / 256.0,
                 round_in=0.5, string_gap_in=0.375, finish_note=u"CLEAR", first_string_in=0.5,
                 grid_clear_in=0.25, bubble_in=0.5, tb_margins_in=(0.5, 0.5, 0.5, 0.5),
                 min_spacing_ratio=0.6, path_half_in=0.15625, path_end_in=0.125, clear_margin_in=0.0625,
                 reach_in=1.0, wall_face="core", defer_to_enlarged=True, dim_words=()):
        self.discipline = discipline
        self.rules = list(rules)
        self.dim_type = dim_type        # dimension type name; "" = the project's default linear type
        # with no type named or picked: the project's linear type whose name has one of these words (the
        # structural set takes the project's structural dimension style)
        self.dim_words = tuple(w.upper() for w in dim_words)
        self.min_gap_in = min_gap_in    # an element closer than this to its grid (on paper) is on the grid
        self.tol_ft = tol_ft            # grids / references closer than this count as the same line
        self.round_in = round_in        # dimension rounding (AIA: 1/2", never finer than 1/4")
        self.string_gap_in = string_gap_in  # space between parallel strings on paper
        self.finish_note = finish_note  # note on the first string when it measures to finish faces
        self.first_string_in = first_string_in  # exterior finish face to the first (innermost) string
        self.grid_clear_in = grid_clear_in      # grid ends reach this far past the outermost string
        self.bubble_in = bubble_in              # grid bubble diameter on paper
        # inside the title block: left, bottom, right, top margins on paper (a title strip goes in here)
        self.tb_margins_in = tb_margins_in
        self.min_spacing_ratio = min_spacing_ratio  # strings may be squeezed to this share of their spacing
        self.path_half_in = path_half_in        # half the band a string's line and text take up
        self.path_end_in = path_end_in          # the band runs this far past the string's ends
        self.clear_margin_in = clear_margin_in  # a moved tag stops this far clear of the band
        # an exterior wall more than this (on paper) behind its side's outermost face is dimensioned on its own
        # short strings just outside it, not from the main strings (1" = 8'-0" at 1/8", 4'-0" at 1/4")
        self.reach_in = reach_in
        self.wall_face = wall_face      # new walls in construction plans: "core" or "finish" (office standard)
        self.defer_to_enlarged = defer_to_enlarged  # leave what an enlarged plan on a sheet shows to that plan

    def rule(self, key):
        for r in self.rules:
            if r.key == key:
                return r
        return None

    def for_view(self, tier, view_kind):
        return [r for r in self.rules if r.applies(tier, view_kind)]


ALL_VIEWS = PLAN_KINDS          # Auto Dimension places strings in plans only (the checker also reads elevations)


def _grid_rules():
    """Every discipline's plans carry the same grid dimensions so the sheets line up."""
    return [
        Rule("grid_chain", "grid_chain", u"Grid to grid chain", paper_offset_in=1.0, views=ALL_VIEWS, rank=4,
             note=u"Outside the overall string; grids make room for it, and it stays inside the title block."),
        Rule("grid_overall", "grid_overall", u"Overall grid dimension", paper_offset_in=0.5, views=ALL_VIEWS, rank=5),
    ]


CURB_KEYS, CURB_WORDS = ("curb",), ("CURB",)
DRAIN_KEYS = ("floor_drain", "floor_sink", "cleanout")
DRAIN_WORDS = ("FLOOR DRAIN", "FLOOR SINK", "CLEANOUT", "CLEAN OUT")


def _roof_penetrations(prefix):
    return Rule(prefix + "_roof", "to_grid", u"Roof penetrations to datum / grid (roof plans)",
                categories=("OST_MechanicalEquipment", "OST_PipeAccessory", "OST_GenericModel"),
                paper_offset_in=0.375, views=(ROOF,), tiers=PLAN_UP, not_keys=CURB_KEYS, not_words=CURB_WORDS,
                note=u"Vents, RTUs, fans: center from two references. Curbs: their edges (the curbs rule).")


# Architectural roof plans (decided 2026-12-11): the roof edge outside to outside, drains and overflows, vents,
# the roof hatch and ladder at their centres; curbs, equipment, skylights, walk pads and crickets by their edges;
# roof piping runs (any size); parapet / coping width. Ridges and valleys are not dimensioned.
ROOF_ITEM_CATS = ("OST_PlumbingFixtures", "OST_PipeAccessory", "OST_PipeFitting", "OST_GenericModel",
                  "OST_SpecialityEquipment", "OST_MechanicalEquipment")
ROOF_CENTER_KEYS = ("roof_drain", "overflow_drain", "vtr", "vent", "ladder")
ROOF_CENTER_WORDS = ("ROOF DRAIN", "OVERFLOW", "VTR", "VENT", "LADDER", "DOWNSPOUT", "SCUPPER")
ROOF_EDGE_KEYS = ("curb", "skylight", "walk_pad", "cricket", "roof_hatch")
ROOF_EDGE_WORDS = ("CURB", "SKYLIGHT", "WALK PAD", "WALKWAY", "CRICKET", "HATCH")
CRICKET_WORDS = ("CRICKET", "SADDLE")


def _ceiling_grid_rule(prefix):
    return Rule(prefix + "_ceiling_grid", "ceiling_grid",
                u"Ceiling grid from the nearest finish wall face; lights by tile count (text)",
                views=(CEILING,), tiers=PLAN_UP,
                note=u"Lay-in troffers, downlights: centred in a tile; linear / slot / strip / pendant: on a line.")


def _arch_roof_rules():
    return [
        Rule("arch_roof_edge", "roof_edge", u"Roof edge outside to outside; crickets located", views=(ROOF,),
             tiers=ALL_TIERS, paper_offset_in=0.75, words=CRICKET_WORDS,
             note=u"Each roof's vertical edge faces, the outermost each way. A roof named cricket / saddle is "
                  u"also located from the nearest grid."),
        Rule("arch_parapet", "parapet", u"Parapet / coping width (TYP.)", views=(ROOF,), tiers=PLAN_UP,
             note=u"Walls the roof plan cuts: face to face, once per width, TYP. when more than one wall has it."),
        Rule("arch_roof_points", "to_grid", u"Roof drains, overflows, vents, hatch, ladder: center to grid",
             categories=ROOF_ITEM_CATS + ("OST_Windows",), keys=ROOF_CENTER_KEYS, words=ROOF_CENTER_WORDS,
             not_keys=("curb",), not_words=("CURB",), paper_offset_in=0.375, views=(ROOF,), tiers=PLAN_UP),
        Rule("arch_roof_edges", "to_edge", u"Curbs, equipment, skylights, walk pads, crickets: edge to grid",
             ref=EDGE, categories=ROOF_ITEM_CATS + ("OST_Windows",), keys=ROOF_EDGE_KEYS,
             words=ROOF_EDGE_WORDS, paper_offset_in=0.375, views=(ROOF,), tiers=PLAN_UP),
        Rule("arch_roof_equipment", "to_edge", u"Roof equipment edge to grid", ref=EDGE,
             categories=("OST_MechanicalEquipment",), not_keys=ROOF_CENTER_KEYS + ROOF_EDGE_KEYS,
             not_words=ROOF_CENTER_WORDS + ROOF_EDGE_WORDS,
             paper_offset_in=0.375, views=(ROOF,), tiers=PLAN_UP),
        Rule("arch_roof_pipes", "main", u"Roof piping runs (any size), centreline to grid",
             categories=("OST_PipeCurves",), paper_offset_in=0.375, views=(ROOF,), tiers=PLAN_UP),
    ]


RULESETS = {
    ARCH: RuleSet(ARCH, _grid_rules() + _arch_roof_rules() + [_ceiling_grid_rule("arch")] + [
        Rule("arch_ext_openings", "exterior", u"Exterior string 1: openings and details", rank=1, ref=CORE,
             tiers=PLAN_UP, note=u"Opening sizes, column to opening."),
        Rule("arch_ext_edges", "exterior", u"Exterior string 2: edges to openings, corners and jogs", rank=2,
             ref=CORE, tiers=ALL_TIERS, note=u"Small scale: wall edge to wall edge, openings left out."),
        Rule("arch_ext_overall", "exterior", u"Exterior string 3: overall, visible extent", rank=3, ref=CORE,
             tiers=ALL_TIERS),
        Rule("arch_interior", "interior", u"Partitions from the nearest exterior wall, else nearest grid", ref=CORE,
             tiers=(PLAN,), clear=True,
             note=u"Core boundary; egress / clearance rooms finish to finish with the note."),
        Rule("arch_callout", "callout", u"Enlarged plan: from one side of the datum wall", ref=CORE,
             tiers=(ENLARGED,), clear=True),
        Rule("arch_stairs", "stair", u"Stairs: run edges and first nosing to grid (enlarged plans)",
             paper_offset_in=0.375, tiers=(ENLARGED,),
             note=u"At a scale where they read (enlarged stair plans); overall plans leave stairs to them."),
        Rule("arch_shafts", "shaft", u"Shafts: wall face to wall face, located to grid (enlarged plans)",
             paper_offset_in=0.375, tiers=(ENLARGED,),
             note=u"Shaft openings and rooms named shaft: the wall faces around them."),
        Rule("arch_demo", "demo", u"Partial demolition extents (demolition plans)", paper_offset_in=0.375,
             tiers=PLAN_UP, note=u"A demolished piece of a wall that stays: its ends along the wall, from the grid."),
    ]),
    STRUCT: RuleSet(STRUCT, _grid_rules() + [
        Rule("str_columns", "to_grid", u"Off-grid columns to grid", categories=("OST_StructuralColumns",),
             paper_offset_in=0.375, tiers=PLAN_UP, note=u"Columns on the grid get no dimension."),
        Rule("str_foundations", "to_grid", u"Isolated footings to grid", on=False,
             categories=("OST_StructuralFoundation",), paper_offset_in=0.375, tiers=PLAN_UP),
        Rule("str_walls", "interior", u"Structural walls to core face, from datum / grid", ref=CORE,
             tiers=PLAN_UP, structural_only=True),
        Rule("str_slab_edge", "slab_edge", u"Slab / deck edges and slab openings from the column grids",
             tiers=PLAN_UP, note=u"Each way: nearest grid - edge - edge - nearest grid; openings located and sized."),
        Rule("str_beams", "beam", u"Beams to grid; beam systems with their spacing; cantilevers to their end",
             categories=("OST_StructuralFraming",), paper_offset_in=0.375, tiers=PLAN_UP,
             note=u"Beams on a grid need none. Moment and cantilever connections show Revit's own symbols; "
                  u"a cantilever without one is reported."),
    ], dim_words=("STRUCT", "S-")),
    MECH: RuleSet(MECH, _grid_rules() + [
        Rule("mech_equipment", "to_edge", u"Mechanical equipment edge to datum / grid", ref=EDGE,
             categories=("OST_MechanicalEquipment",), paper_offset_in=0.375, tiers=PLAN_UP),
        _roof_penetrations("mech"),
        Rule("mech_curbs", "to_edge", u"Roof curbs edge to datum / grid (roof plans)", ref=EDGE,
             categories=("OST_GenericModel", "OST_SpecialityEquipment", "OST_MechanicalEquipment"),
             keys=CURB_KEYS, words=CURB_WORDS, paper_offset_in=0.375, views=(ROOF,), tiers=PLAN_UP,
             note=u"A curb by its ODI Item Key \"curb\" or \"CURB\" in its name: the edge nearer the grid."),
        Rule("mech_ducts", "main", u"Duct mains (12\" and up), centreline to grid", categories=("OST_DuctCurves",),
             paper_offset_in=0.375, tiers=PLAN_UP, min_size_in=12.0,
             note=u"Mains only: the duct's larger side 12\" and up. No inverts."),
    ]),
    ELEC: RuleSet(ELEC, _grid_rules() + [
        Rule("elec_equipment", "to_edge", u"Panels and electrical equipment edge to datum / grid", ref=EDGE,
             categories=("OST_ElectricalEquipment",), paper_offset_in=0.375, tiers=PLAN_UP),
        Rule("elec_lights", "to_grid", u"Lights, center from two sources", categories=("OST_LightingFixtures",),
             paper_offset_in=0.375, tiers=PLAN_UP, views=(CEILING, FLOOR),
             note=u"In a gridded ceiling the tile counts locate them instead (the ceiling grid rule)."),
        _ceiling_grid_rule("elec"),
    ]),
    PLUMB: RuleSet(PLUMB, _grid_rules() + [
        Rule("plb_fixtures", "to_grid", u"Plumbing fixtures, center from two sources",
             categories=("OST_PlumbingFixtures",), paper_offset_in=0.375, tiers=PLAN_UP,
             not_keys=DRAIN_KEYS, not_words=DRAIN_WORDS),
        Rule("plb_drains", "to_grid", u"Floor drains, floor sinks and cleanouts, center to datum / grid",
             categories=("OST_PlumbingFixtures", "OST_PlumbingEquipment", "OST_PipeAccessory", "OST_PipeFitting",
                         "OST_SpecialityEquipment", "OST_GenericModel"),
             keys=DRAIN_KEYS, words=DRAIN_WORDS, paper_offset_in=0.375, tiers=PLAN_UP,
             note=u"By ODI Item Key (floor_drain, floor_sink, cleanout) or name; any category they are modelled in."),
        Rule("plb_equipment", "to_edge", u"Plumbing equipment edge to datum / grid", ref=EDGE,
             categories=("OST_PlumbingEquipment",), paper_offset_in=0.375, tiers=PLAN_UP),
        _roof_penetrations("plb"),
        Rule("plb_pipes", "main", u"Pipe mains (4\" and up), centreline to grid", categories=("OST_PipeCurves",),
             paper_offset_in=0.375, tiers=PLAN_UP, views=(FLOOR, ROOF), min_size_in=4.0,
             note=u"Mains only: 4\" diameter and up, underground included. No inverts."),
    ]),
}


# ---------------------------------------------------------------------------
# Which rules a view gets
# ---------------------------------------------------------------------------
_VIEW_DISCIPLINE = {
    "Architectural": ARCH, "Structural": STRUCT, "Mechanical": MECH, "Electrical": ELEC, "Plumbing": PLUMB,
}

# Words in a sub-discipline / view name that settle the discipline when Revit's own is too coarse
# (Mechanical views are often used for plumbing).
_NAME_HINTS = (
    (PLUMB, ("PLUMB", "SANITARY", "DOMESTIC WATER", " P-", "WASTE")),
    (ELEC, ("ELEC", "POWER", "LIGHTING", " E-")),
    (MECH, ("MECH", "HVAC", " M-")),
    (STRUCT, ("STRUCT", "FRAMING", "FOUNDATION", " S-")),
    (ARCH, ("ARCH", " A-")),
)


def detect_discipline(view_discipline, sub_discipline=u"", view_name=u"", odi_rules=u""):
    """(discipline, ask). ODI Dim Rules on the view wins; then sub-discipline / name hints; then Revit's
    discipline. Coordination views and anything unrecognised return ask=True: the user chooses."""
    if odi_rules:
        for d in DISCIPLINES:
            if odi_rules.strip().lower() == d.lower():
                return d, False
    import re
    text = u" " + u" ".join([sub_discipline or u"", view_name or u""]).upper()
    for disc, words in _NAME_HINTS:
        for w in words:
            # at the start of a word only: CONSTRUCTION is not STRUCTural, SELECT not ELECtrical
            if re.search(u"(?<![A-Z0-9])" + re.escape(w.strip()), text):
                return disc, False
    disc = _VIEW_DISCIPLINE.get(str(view_discipline or ""))
    if disc is None:
        return ARCH, True
    return disc, False


def tier(view_scale, parent_scale=None):
    """Scale tier of a view. Typical ODI plans are 1/4" (1/8" or 1/16" for larger buildings), so those are
    all PLAN. A view that refers back to a parent view drawn at a smaller scale (a callout, larger scale
    number on the parent) is ENLARGED. Smaller than 1/16" (key plans) is SMALL."""
    if parent_scale and parent_scale > view_scale:
        return ENLARGED
    if view_scale > SMALL_ABOVE:
        return SMALL
    return PLAN


def view_kind(is_ceiling, view_name=u"", level_name=u"", section_kind=None):
    """floor / ceiling / roof for plans; elevation / section for those views (section_kind from revit_io)."""
    if section_kind in (ELEVATION, SECTION):
        return section_kind
    if is_ceiling:
        return CEILING
    if u"ROOF" in (u"{0} {1}".format(view_name or u"", level_name or u"")).upper():
        return ROOF
    return FLOOR


CONSTRUCTION, ENLARGED_DIM, FURNITURE, FINISH, DEMOLITION, RCP, RESTROOM = (
    "construction", "enlarged", "furniture", "finish", "demolition", "rcp", "restroom")
PURPOSE_WORDS = ((DEMOLITION, (u"DEMO",)), (FURNITURE, (u"FURNITURE", u"FF&E", u"FFE", u"EQUIPMENT PLAN")),
                 (FINISH, (u"FINISH",)),
                 (RESTROOM, (u"W/C", u"RESTROOM", u"TOILET", u"WASHROOM", u"LAVATOR")),
                 (ENLARGED_DIM, (u"ENLARGED",)))


def view_purpose(is_ceiling, view_name=u""):
    """What the plan is for, which decides what deserves a dimension and to which face (03_Engine.md section 0).
    Reflected ceiling plans first; then the words in the view name; else a construction plan."""
    if is_ceiling:
        return RCP
    name = (view_name or u"").upper()
    for purpose, words in PURPOSE_WORDS:
        if any(w in name for w in words):
            return purpose
    return CONSTRUCTION


def needs_finish_faces(room_name, flagged=False):
    """Egress and strict-clearance rooms are dimensioned finish face to finish face."""
    if flagged:
        return True
    name = (room_name or u"").upper()
    return any(w in name for w in CLEAR_ROOM_WORDS)


def paper_to_model(paper_in, view_scale):
    """Inches on the sheet -> feet in the model for a view at 1:view_scale."""
    return paper_in / 12.0 * float(view_scale)


# ---------------------------------------------------------------------------
# Coverage: what each plan type must locate (Dimension Check, docs/AutoDimension/02_Assistant.md section 4)
# ---------------------------------------------------------------------------
INSTANCE, WALL, OPENING = "instance", "wall", "opening"


class Req(object):
    """One row of a plan type's requirements table.

    kind      instance: a family instance, located along its own X and Y (dirs 2) or X only (dirs 1)
              wall:     an interior partition, located across its run (one direction)
              opening:  a door / window in an exterior wall, located along the wall (one direction)
    categories  BuiltInCategory names searched
    keys        ODI Item Key / ODI Family Item values that make an element this item
    words       family or type name words (upper case) that do, when it has no key
                (no keys and no words: every element of the categories not taken by an earlier row)
    measure     center / edge (what the suggested dimension measures to; coverage counts any reference)
    """

    def __init__(self, key, label, kind=INSTANCE, categories=(), keys=(), words=(), measure=CENTER, dirs=2,
                 required=True, tiers=PLAN_UP, views=(FLOOR,), note=u"", accept=()):
        self.key = key
        self.label = label
        self.kind = kind
        self.categories = tuple(categories)
        self.keys = tuple(keys)
        self.words = tuple(words)
        self.measure = measure
        self.dirs = dirs
        self.required = required
        self.tiers = tuple(tiers)
        self.views = tuple(views)
        self.note = note
        self.accept = tuple(accept)     # other disciplines whose items this row also takes
        self.discipline = None          # the table it is in (set below)

    def applies(self, tier, view_kind):
        return tier in self.tiers and view_kind in self.views

    def matches(self, category, item_key=u"", name=u"", disc=None, firm=True):
        """disc: the element's discipline (element_discipline); firm: it was said (marker, family, key), not just
        taken from the category. An element firmly of another discipline is not this row's. One whose category
        only suggests another discipline (a water heater in Mechanical Equipment) is, when its key or name names
        this row. An element of a shared category with no discipline is nobody's (it is reported)."""
        if category not in self.categories:
            return False
        if disc is None and category in SHARED_CATEGORIES:
            return False
        if disc is not None and disc != self.discipline and disc not in self.accept:
            return False if firm else self._hit(item_key, name)
        if not self.keys and not self.words:
            return True
        return self._hit(item_key, name)

    def _hit(self, item_key, name):
        if item_key and item_key.strip().lower() in self.keys:
            return True
        up = (name or u"").upper()
        return any(w in up for w in self.words)

    def __repr__(self):
        return "<Req {0}>".format(self.key)


# Which discipline a category belongs to. Shared categories (generic models, specialty equipment, furniture,
# casework, food service) carry no discipline of their own: the element or its family says it (ODI Discipline on the
# element, ODI Family Discipline in the family), or its ODI Item Key does; otherwise Dimension Check lists it as
# unsure, so it can be marked once and land on the right plans from then on.
CATEGORY_DISCIPLINE = {
    "OST_PlumbingFixtures": PLUMB, "OST_PlumbingEquipment": PLUMB, "OST_PipeAccessory": PLUMB,
    "OST_PipeFitting": PLUMB, "OST_PipeCurves": PLUMB,
    "OST_MechanicalEquipment": MECH, "OST_DuctTerminal": MECH, "OST_DuctAccessory": MECH, "OST_DuctCurves": MECH,
    "OST_ElectricalEquipment": ELEC, "OST_ElectricalFixtures": ELEC, "OST_LightingFixtures": ELEC,
    "OST_LightingDevices": ELEC, "OST_FireAlarmDevices": ELEC, "OST_CommunicationDevices": ELEC,
    "OST_DataDevices": ELEC,
    "OST_StructuralColumns": STRUCT, "OST_StructuralFoundation": STRUCT, "OST_StructuralFraming": STRUCT,
    "OST_Walls": ARCH, "OST_Doors": ARCH, "OST_Windows": ARCH, "OST_Stairs": ARCH,
}
SHARED_CATEGORIES = ("OST_GenericModel", "OST_SpecialityEquipment", "OST_Furniture", "OST_Casework",
                     "OST_FoodServiceEquipment", "OST_MedicalEquipment", "OST_Columns", "OST_Entourage")
DISCIPLINE_PARAM = "ODI Discipline"              # on the element (project parameter): overrides everything
FAMILY_DISCIPLINE_PARAM = "ODI Family Discipline"  # in the family, every type: set once for every placement

_ACCESSORY_KEYS = ("grab_side", "grab_rear", "grab_vert", "tp", "napkin", "seat_cover", "mirror", "soap", "towel",
                   "dryer", "hook", "baby")


def parse_discipline(text):
    t = (text or u"").strip().lower()
    for d in DISCIPLINES:
        if t and (t == d.lower() or d.lower().startswith(t)):
            return d
    return None


def element_discipline(category, marker=u"", family_marker=u"", item_key=u""):
    """(discipline or None, how): "marked" (ODI Discipline), "family" (ODI Family Discipline), "category",
    "key" (ODI Item Key of a shared category), or None for a shared category nothing tells."""
    d = parse_discipline(marker)
    if d:
        return d, "marked"
    d = parse_discipline(family_marker)
    if d:
        return d, "family"
    if category not in SHARED_CATEGORIES:
        d = CATEGORY_DISCIPLINE.get(category)
        return (d, "category") if d else (None, None)
    d = KEY_DISCIPLINE.get((item_key or u"").strip().lower())
    return (d, "key") if d else (None, None)


def guess_discipline(category, name=u""):
    """For an unsure element: (discipline, row) whose name words match, to propose when asking. Or (None, None)."""
    up = (name or u"").upper()
    for d in DISCIPLINES:
        for r in REQUIREMENTS.get(d, []):
            if category in r.categories and any(w in up for w in r.words):
                return d, r
    return None, None


_PLB_CATS = ("OST_PlumbingFixtures", "OST_PlumbingEquipment", "OST_PipeAccessory", "OST_SpecialityEquipment",
             "OST_GenericModel")
_ROOF_CATS = ("OST_MechanicalEquipment", "OST_PlumbingFixtures", "OST_PipeAccessory", "OST_GenericModel",
              "OST_SpecialityEquipment")

REQUIREMENTS = {
    PLUMB: [
        Req("floor_sink", u"Floor sinks", categories=_PLB_CATS, keys=("floor_sink",), words=("FLOOR SINK",)),
        Req("floor_drain", u"Floor drains", categories=_PLB_CATS, keys=("floor_drain",), words=("FLOOR DRAIN",)),
        Req("cleanout", u"Cleanouts", categories=_PLB_CATS + ("OST_PipeFitting",), keys=("cleanout",),
            words=("CLEANOUT", "CLEAN OUT")),
        Req("grease_int", u"Grease interceptors", categories=_PLB_CATS, keys=("grease_int",),
            words=("INTERCEPTOR",), measure=EDGE),
        Req("water_heater", u"Water heaters", categories=_PLB_CATS + ("OST_MechanicalEquipment",),
            keys=("water_heater",), words=("WATER HEATER",), measure=EDGE),
        Req("roof_drain", u"Roof drains and overflows", categories=_ROOF_CATS,
            keys=("roof_drain", "overflow_drain"), words=("ROOF DRAIN", "OVERFLOW"), views=(ROOF,)),
        Req("vtr", u"Vents through roof", categories=_ROOF_CATS, keys=("vtr", "vent"),
            words=("VTR", "VENT THRU", "VENT THROUGH"), views=(ROOF,)),
        Req("fixtures_enl", u"Fixtures", categories=("OST_PlumbingFixtures",), tiers=(ENLARGED,)),
        Req("fixtures", u"Other fixtures", categories=("OST_PlumbingFixtures",), required=False, tiers=(PLAN,)),
    ],
    MECH: [
        Req("mech_equipment", u"Mechanical equipment", categories=("OST_MechanicalEquipment",), measure=EDGE,
            views=(FLOOR, ROOF)),
        Req("curb", u"Curbs", categories=("OST_GenericModel", "OST_SpecialityEquipment"), keys=("curb",),
            words=("CURB",), measure=EDGE, views=(ROOF,)),
        Req("diffusers", u"Diffusers and grilles", categories=("OST_DuctTerminal",), required=False,
            views=(CEILING,)),
    ],
    ELEC: [
        Req("panels", u"Panels and electrical equipment", categories=("OST_ElectricalEquipment",), measure=EDGE),
        Req("lights", u"Lights", categories=("OST_LightingFixtures",), views=(CEILING, FLOOR)),
    ],
    STRUCT: [
        Req("columns", u"Columns", categories=("OST_StructuralColumns",)),
        Req("footings", u"Isolated footings", categories=("OST_StructuralFoundation",), required=False),
    ],
    ARCH: [
        Req("partitions", u"Partitions", kind=WALL, categories=("OST_Walls",), dirs=1, tiers=(PLAN, ENLARGED)),
        Req("ext_openings", u"Exterior doors and windows", kind=OPENING, categories=("OST_Doors", "OST_Windows"),
            dirs=1),
        Req("roof_hatch", u"Roof hatch", categories=_ROOF_CATS + ("OST_Windows",), keys=("roof_hatch",),
            words=("HATCH",), measure=EDGE, views=(ROOF,)),
        Req("arch_fixtures", u"Plumbing fixtures", categories=("OST_PlumbingFixtures",), tiers=(ENLARGED,),
            accept=(PLUMB,)),
        Req("elev_openings", u"Doors and windows: location and heights", categories=("OST_Doors", "OST_Windows"),
            measure=EDGE, tiers=ALL_TIERS, views=(ELEVATION, SECTION)),
        Req("accessory_heights", u"Toilet accessories and grab bars: mounting heights",
            categories=("OST_SpecialityEquipment", "OST_GenericModel", "OST_Furniture"),
            keys=_ACCESSORY_KEYS, words=("GRAB BAR", "DISPENSER", "MIRROR", "DRYER"), dirs=1, measure=EDGE,
            tiers=ALL_TIERS, views=(ELEVATION, SECTION)),
    ],
}
REQUIREMENTS[PLUMB] += [
    Req("fixture_heights", u"Fixture mounting heights", categories=("OST_PlumbingFixtures",), dirs=1, measure=EDGE,
        tiers=ALL_TIERS, views=(ELEVATION, SECTION)),
]
REQUIREMENTS[ELEC] += [
    Req("device_heights", u"Device mounting heights", categories=("OST_ElectricalFixtures", "OST_LightingDevices",
        "OST_FireAlarmDevices", "OST_LightingFixtures"), dirs=1, tiers=ALL_TIERS, views=(ELEVATION, SECTION),
        required=False),
]
for _d, _rows in REQUIREMENTS.items():
    for _r in _rows:
        _r.discipline = _d

# Elevations / sections (decided 2026-12-11): the heights each discipline gives from the level below, beside what the
# requirements table locates. what -> (label below the string, which edge: "T" top / "B" bottom).
ELEV_HEIGHT_KINDS = {
    "ceiling": (u"CLG.", "B"),          # ceiling heights; ceilings at more than one height show the jog
    "parapet": (u"T.O. PARAPET", "T"),
    "roof": (u"T.O. ROOF", "T"),
    "shelf": (u"T.O. SHELF", "T"),      # also checked against the reach range
    "light": (u"CLR.", "B"),            # clearance under lights
    "beam": (u"T.O.S.", "T"),           # top of steel
    "bearing": (u"BRG.", "T"),          # a beam's bearing: the top of the wall it sits on
    "equipment": (u"", "B"),            # equipment heights: its bottom (and top when it is tall)
}
ELEV_HEIGHTS = {
    ARCH: ("ceiling", "parapet", "roof", "shelf", "light"),
    STRUCT: ("beam", "bearing"),
    MECH: ("equipment",),
    ELEC: ("light",),
    PLUMB: (),
}
# ADA 2010 308.2 / 308.3: unobstructed forward and side reach, 15" to 48" above the floor
REACH_LO_IN = 15.0
REACH_HI_IN = 48.0


# An ODI Item Key that only one discipline's table asks for tells the discipline of an element in a shared category.
KEY_DISCIPLINE = {}
for _d, _rows in REQUIREMENTS.items():
    for _r in _rows:
        for _k in _r.keys:
            KEY_DISCIPLINE[_k] = _d if KEY_DISCIPLINE.get(_k, _d) == _d else None


def requirements(discipline, tier_name, view_kind_name):
    """The requirements table rows for a plan type."""
    return [r for r in REQUIREMENTS.get(discipline, []) if r.applies(tier_name, view_kind_name)]
