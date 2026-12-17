# -*- coding: utf-8 -*-
"""The settings column of the Create tab, as a short list (docs/UI_STANDARD.md section 1): createtab builds it with
odishared.ui.form (grey category bars, label | value rows) instead of hand-written XAML. Pure Python, no WPF.

Each control keeps the name the tab has always used (cbWC, tbAlong, chkDwv ...): those names are the keys of the
settings saved with a restroom and with the last use (createtab COMBO_KEYS / TEXT_KEYS / CHECK_KEYS), so restrooms
placed before read back the same. dev_tools/verify_adarestroom.py checks that every saved key has exactly one row here
of the right kind.

Rows:
    ("combo", name, label, tip)                     a ComboBox; createtab fills its ItemsSource
    ("text", name, label, default, tip)             a TextBox (lengths are tidied by createtab)
    ("check", name, text, default, tip)             a CheckBox on a row of its own
    ("radio", label, [(name, text, default, tip)], note)   RadioButtons of one group on one row; note: a hint line
                                                    under them (a TextBlock name) or None
    ("info", name, text)                            a grey line the tab fills in
    ("hint", text)                                  a grey line that stays
    ("panel", name)                                 an empty StackPanel the tab fills (accessories, families, compass)
    ("group", name, rows)                           a StackPanel holding rows, shown / enabled as one
Categories: (key, title, open, rows), in the order the designer thinks."""

SPEC = [
    ("what", u"Restroom", True, [
        ("radio", u"Room type", [("rbUnisex", u"Unisex", True, None), ("rbMen", u"Men", False, None),
                                 ("rbWomen", u"Women", False, None)], None),
        ("radio", u"Users", [("rbSingle", u"Single-user", True, u"One person at a time: a room of its own"),
                             ("rbMulti", u"Multi-user (stalls)", False,
                              u"Stalls, urinals and lavatories for the fixture count, a men's or a women's room")], None),
        ("combo", "cbMPair", u"Other room", u"Men's and women's rooms together, one the mirror image of the other. Pick the "
                                            u"mirror axis: the back wall (back to back on one wet wall, both rooms' WCs and "
                                            u"urinals on it) or a side wall (side by side on one corridor, the back walls in "
                                            u"one line). Room type picks the one you arrange."),
        ("info", "txtSub", u""),
    ]),
    ("count", u"Fixture count", False, [
        ("combo", "cbOccupancy", u"Occupancy", u"The group on the code summary (IBC 2024 chapter 3), with its row of IBC Table 2902.1."),
        ("text", "tbOccLoad", u"Occupant load", u"",
         u"The occupant load the restrooms serve (IBC 1004), split evenly between men and women (IBC 2902.1.1)."),
        ("info", "txtCount", u"Type the occupant load to see how many fixtures the code asks for."),
    ]),
    ("stalls", u"Stall setup", False, [
        ("hint", u"Multi-user rooms. From the count: as many as the occupant load asks for."),
        ("combo", "cbMWc", u"Stalls", u"All stalls together, the accessible one included."),
        ("combo", "cbMAmb", u"Ambulatory stall", u"ADA 213.3.1: one where there are 6 or more WCs and urinals together."),
        ("combo", "cbMUr", u"Urinals", u"Men's rooms."),
        ("combo", "cbMLav", u"Lavatories", None),
        ("combo", "cbMStdW", u"Standard stall width", u"30 in at least (IPC 405.3.3). The accessible stall is 60 in, the "
                                                       u"ambulatory one 36 in."),
        ("combo", "cbMDepth", u"Stall depth", u"60 in at least for the ambulatory and standard stalls."),
        ("text", "tbMWet", u"Wet wall pipe space (in)", u"", u"Clear, between the back walls of a pair back to back. Blank: by "
                                                             u"the fixtures on them (wall-hung WCs 18, urinals 12, floor "
                                                             u"WCs 8). Practice, not code: the plumbing design confirms it."),
        ("info", "txtMSetup", u""),
    ]),
    ("size", u"Size", True, [
        ("check", "chkFitSpace", u"Hold a given size (else the smallest that passes)", False, None),
        ("text", "tbAlong", u"Along corridor", u"7'-0\"",
         u"Clear, along the corridor wall. Feet and inches as in Revit: 7'-4\", 7' 4, 88\"."),
        ("text", "tbDeep", u"Depth", u"6'-6\"",
         u"Clear, from the corridor wall. Feet and inches as in Revit: 6'-6\", 6' 6, 78\"."),
        ("check", "chkTarget", u"Aim for a target area", False, None),
        ("text", "tbTarget", u"Target area (sf)", u"50", None),
    ]),
    ("door", u"Door and corridor", True, [
        ("combo", "cbDoorLeaf", u"Door leaf", u"ADA 404.2.3: 32 in clear opening at least."),
        ("radio", u"Door swing", [("rbSwingAuto", u"Auto", True, u"In, unless it can't comply"),
                                  ("rbSwingIn", u"In", False, None), ("rbSwingOut", u"Out", False, None)],
         "txtSwingNote"),
        ("text", "tbHingeOff", u"Hinge side offset", u"0'-4\"",
         u"From the side wall finish to the hinge jamb: 2\" to 3'-0\". A bare number is inches."),
        ("info", "txtHingeNote", u""),
        ("text", "tbCorridorW", u"Corridor width", u"5'-0\"",
         u"Clear corridor width, feet and inches as in Revit: 5'-0\", 5' 6, 66\"."),
        ("text", "tbCount", u"Rooms in a row", u"1", u"Several restrooms side by side, sharing their side walls."),
        ("check", "chkMirror", u"Mirror every other room in the row", False, None),
    ]),
    ("fixtures", u"Fixtures", True, [
        ("combo", "cbWC", u"Water closet", u"ADA 604.4: seat 17 to 19 in high."),
        ("combo", "cbWcCl", u"WC from the side wall", u"ADA 604.2: centreline 16 to 18 in from the side wall."),
        ("combo", "cbLav", u"Lavatory", u"ADA 606.3: rim 34 in high at most, knee clearance under it."),
        ("combo", "cbUrinal", u"Urinal", u"ADA 605.2: rim 17 in high at most. Men's rooms."),
        ("check", "chkFloorDrain", u"Floor drain with trap primer (placed out of the way)", False, None),
        ("check", "chkMirrorPrivacy", u"Mirror may not face the door opening (privacy)", True, None),
    ]),
    ("acc", u"Accessories", False, [
        ("hint", u"Include  |  If no room"),
        ("panel", "accPanel"),
        ("hint", u"Placed after the fixtures, by rule: soap, towel / dryer and GFCI around the lavatory; switch, hook and "
                 u"sign by the door latch. Grow: the room gets bigger to fit it. Drop: left out with a warning instead."),
    ]),
    ("finishes", u"Walls and finishes", False, [
        ("combo", "cbWallFinish", u"Wall finish", None),
        ("combo", "cbFloorFinish", u"Floor finish", None),
        ("combo", "cbCeiling", u"Ceiling", None),
        ("combo", "cbCeilingH", u"Ceiling height", None),
    ]),
    ("plumbing", u"Plumbing", False, [
        ("hint", u"The basic rough-in: each fixture's connection points in the wall or floor, a main per system, and a "
                 u"cut-off at the end of the row for the building's pipe to join. Vents and cleanouts are for the "
                 u"plumbing design: the tool draws none, and leaves the vents that stand as they are."),
        ("hint", u"Point the compass to the sewer: the WC's wall goes to that side where a layout passes, and every "
                 u"system's cut-off to that end of the row."),
        ("check", "chkDwv", u"Drain", True, u"A branch from each fixture to one main, falling to its cut-off."),
        ("check", "chkPipes", u"Cold and hot water", True,
         u"Mains above the ceiling and a drop to each fixture; the floor drain's trap primer off the nearest cold pipe."),
        ("combo", "cbDwvPipeType", u"Drain pipe", u"Project pipe type; its fittings come from its routing preferences."),
        ("combo", "cbCwPipeType", u"Cold water pipe", u"Project pipe type; its fittings come from its routing preferences."),
        ("combo", "cbHwPipeType", u"Hot water pipe", u"Project pipe type; its fittings come from its routing preferences."),
        ("group", "gridDwv", [
            ("panel", "pnlFlow"),
            ("combo", "cbDwvOutlet", u"On Auto, leaves the row at", None),
            ("text", "tbInvert", u"Sewer invert below floor (in)", u"", u"Blank: the tool works it out."),
            ("combo", "cbDwvSlope", u"Slope", u"IPC 704.1: 1/4 in per ft for 2 1/2 in and under, 1/8 in for 3 in and up."),
        ]),
        ("text", "tbPsi", u"Static pressure (psi)", u"60", u"Pressure at the street main."),
        ("text", "tbElev", u"Rise (ft)", u"4", u"Height of the fixtures above the main."),
        ("text", "tbLoss", u"Losses (psi)", u"8", u"Meter, backflow preventer and fittings."),
    ]),
    ("hvac", u"Ventilation (HVAC)", False, [
        ("check", "chkHvacDuct", u"Exhaust and supply duct", True,
         u"A collar on each fan or grille and a main above the ceiling to its cut-off."),
        ("combo", "cbDuctType", u"Duct type", u"Project duct type for exhaust and supply stubs (round preferred)."),
    ]),
    ("light", u"Electrical & lighting", False, [
        ("combo", "cbLight", u"Light fixture", None),
        ("check", "chkElecCircuits", u"Power and lighting circuits", True,
         u"Circuits that fit are kept; devices without one get one."),
        ("combo", "cbElecPanel", u"Electrical panel",
         u"Panelboard for lighting, fan, GFCI, and hand dryer circuits."),
        ("check", "chkConduit", u"Conduit stub-ups", True,
         u"From each power device up the wall to 6 in above the ceiling."),
        ("combo", "cbConduitType", u"Conduit type",
         u"Project conduit type (EMT preferred) routed in Band 1B above ceiling."),
    ]),
    ("place", u"Placement in the model", True, [
        ("radio", u"Place", [("rbPlaceRoom", u"In a Room, or along a line", True,
                              u"Select or pick the Room, then its corridor wall: the layout is planned for the size between "
                              u"the walls that are there. No Room (press Esc), or a row of several: pick the reference plane, "
                              u"wall or line of the corridor wall and the side the restroom is on."),
                             ("rbPlaceWall", u"Against a wall, with offsets", False, None)], None),
        ("group", "pnlPlaceRoom", [
            ("info", "txtPickRoom", u"No room picked yet: Place asks for it."),
        ]),
        ("group", "gridPlaceWall", [
            ("text", "tbOffAlong", u"Offset along wall", u"0'-0\"",
             u"From the end of the wall nearest the point you pick, to the room's corner (base-wall face)."),
            ("text", "tbOffDepth", u"Offset from face", u"0'-0\"",
             u"From the picked wall's room-side face to the room's corridor-side face. 0 = against the wall."),
            ("hint", u"Pick the wall, then a point on the room side near the end to measure from."),
        ]),
    ]),
    ("model", u"In the model", False, [
        ("check", "chkBaseWalls", u"Also build base walls and the door (fresh model)", False, None),
        ("combo", "cbBaseWall", u"Base wall type", None),
        ("combo", "cbDoorFamily", u"Door family", None),
        ("text", "tbPartition", u"Partition between rooms (in)", u"4.875", None),
        ("check", "chkClearances", u"ADA clearance zones and the 60\" turning circle (outline in plan, see-through in 3D)",
         True, None),
        ("check", "chkRefPlanes", u"Reference planes", True, None),
        ("check", "chkRoom", u"A Room element per restroom", True, None),
        ("check", "chkShowFams", u"Use project families instead of the ODI ones", False, None),
        ("info", "txtFamHint", u"Your family is centred on the item, set back to the wall face and set to the planned "
                               u"mounting height. Tip: click an item in the plan to pick its family."),
        ("panel", "famPanel"),
    ]),
]


def rows(spec=None):
    """Every row, groups opened, in order."""
    out = []

    def walk(rs):
        for r in rs:
            out.append(r)
            if r[0] == "group":
                walk(r[2])
    for _k, _t, _o, rs in (spec or SPEC):
        walk(rs)
    return out


def names(spec=None):
    """{control name: kind} of every named control the list makes."""
    out = {}
    for r in rows(spec):
        k = r[0]
        if k == "radio":
            for n, _t, _d, _tip in r[2]:
                out[n] = "radio"
            if r[3]:
                out[r[3]] = "info"
        elif k in ("combo", "text", "check", "info", "panel", "group"):
            out[r[1]] = k
    return out
