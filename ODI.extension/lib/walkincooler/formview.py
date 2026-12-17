# -*- coding: utf-8 -*-
"""The settings column of the Walk-In Cooler window, built with odishared.ui.form from the list below instead of
hand-written XAML: grey category bars and label | value rows, as in every ODI window (docs/UI_STANDARD.md).

The settings stay in the view model (viewmodel.CoolerAppViewModel: the builder reads it). A control writes its own
setting to the view model when the user changes it; the view model's PropertyChanged then re-plans the cooler, and
View.refresh() shows the view model in the controls again (a fix, a chip or the room fit may have changed it).

    view = build(win, vm, win.pnlForm, win.pnlRoomForm, on_button)
    view.refresh(vm)

SPEC is plain data (CPython reads it in dev_tools/verify_walkincooler.py); build() needs WPF (IronPython).

A row: (kind, name, label, content, tip, when)
    combo   Selected<name> of <name>Options
    anchor  the anchor <name> (odishared.ui.form.anchor); content: {"along", "back", "ends"}
    text    the text setting <name>, kept as typed
    check   the switch <name>; content is the words beside the box
    info    a grey line the view model works out: "<label>: <name>"
    button  a button the window wires (on_button(name, button))
    when    None, or "L" / "rect": the row shows for that shape only; "free": when there is no room
"""

SPEC = (
    ('room', None, True, (
        ('combo', 'KeepTo', u'Keep to', None,
         u'Which end of the reference wall the cooler stands at, seen facing the glass doors', 'rect'),
        ('check', 'FitRoom', u'Size', u'Largest that fits',
         u'Most doors, then the greatest depth up to 12 ft. Typing a number of doors or a depth turns this off.', None),
        ('combo', 'FrontMode', u'In front of doors', None,
         u'Aisle in this room: the space people need is kept inside the room. Open: the glass doors face another space.', None),
        ('text', 'FrontClearIn', u'Aisle at doors (in)', None,
         u'Clear in front of the glass doors. Blank: door width plus 36 in., so people can pass an open door. At least 44 in.', None),
        ('text', 'EntryClearIn', u'At entry door (in)', None,
         u'Clear in front of the entry door. Blank: 60 in. At least 44 in.', None),
        ('text', 'WallGapIn', u'Gap to walls (in)', None,
         u'Air space between the box and the room walls', None),
        ('check', 'UseMinimums', u'', u'Use code-minimum clearances',
         u'44 in. in front of the glass doors and at the entry door instead of the preferred sizes', None),
    )),
    ('box', u'Box', True, (
        ('combo', 'Shape', u'Shape', None,
         u'L-shape: two wings with glass doors, sharing a corner', None),
        ('combo', 'Turn', u'Wing 2', None,
         u'Where wing 2 joins wing 1, seen facing the glass doors of wing 1', 'L'),
        ('combo', 'DoorsFace', u'Glass doors on', None,
         u'Inside: the backs stand along a room corner and the doors face each other across the inner corner. Outside: the doors are on the two long outer sides.', 'L'),
        ('text', 'DoorCount', u'Display doors', None,
         u'Number of glass display doors', None),
        ('text', 'StorageArea', u'Storage area (sq ft)', None,
         u'Without a room, in place of the number of doors: the clear floor inside the box. The tool finds the doors and the depth with the least floor. Typing a number of doors clears it.', 'free'),
        ('check', 'Smallest', u'Size', u'Smallest that works',
         u'Without a room: the depth with the least floor for these doors or this storage area, with the aisle at the glass doors and the space at the entry door, and every check met. Typing a depth turns it off.', 'free'),
        ('combo', 'DoorSize', u'Door size', None,
         u'Width and height of one glass display door', None),
        ('text', 'ClearDepthFt', u'Clear depth (ft)', None,
         u'Clear interior depth, front to back (min 7.5 ft)', None),
        ('text', 'DoorCount2', u'Wing 2 doors', None,
         u'Number of glass display doors of wing 2. Display doors above is wing 1.', 'L'),
        ('text', 'ClearDepth2Ft', u'Wing 2 depth (ft)', None,
         u'Clear interior depth of wing 2. Blank: as wing 1.', 'L'),
        ('text', 'Wing1LengthFt', u'Wing 1 length (ft)', None,
         u'Outside length of wing 1 along its doors. Blank: as its doors need. Longer: solid panel at its free end.', 'L'),
        ('text', 'Wing2LengthFt', u'Wing 2 length (ft)', None,
         u'Outside length of wing 2 along its doors. Blank: as its doors need. Follows wing 1 while the area is held.',
         'L'),
        ('text', 'DoorShiftFt', u'Doors shift (ft)', None,
         u'Moves the display doors along their wall, right as you face them (negative: left); the box stays, and they '
         u'go no closer than 6 in to a side wall. On an L, the doors of wing 1 (a longer wing gives them room). Blank: '
         u'where the tool puts them.', None),
        ('text', 'DoorShift2Ft', u'Wing 2 doors shift (ft)', None,
         u'Moves the doors of wing 2 along the wing, right as you face them (negative: left).', 'L'),
        ('check', 'HoldArea', u'Floor area', u'Hold the floor area',
         u'Keeps the clear floor area it has now: when wing 1 gets longer or shorter, wing 2 follows.', 'L'),
        ('info', 'AreaText', u'Area', None,
         None, 'L'),
        ('combo', 'CeilingHeight', u'Ceiling height', None,
         u'Clear height inside the box, floor to ceiling panels', None),
        ('combo', 'PanelThickness', u'Panels', None,
         u'Insulated panel thickness. 10 CFR 431.306: R-25 for a cooler, R-32 for a freezer', None),
        ('combo', 'PanelFinish', u'Panel finish', None,
         u'Panels have a 3/16 in painted stainless steel skin on both sides of the insulation. The inside is always white.', None),
        ('combo', 'HingeSide', u'Hinge side jambs', None,
         u'The side the display doors are hinged on', None),
        ('check', 'FloorInsulated', u'Floor', u'Insulated floor panels',
         u'Always on for a freezer. A cooler always gets 6 in red quarry tile.', None),
        ('info', 'FloorText', None, None,
         None, None),
        ('info', 'DoorBankWidthDisplay', u'Door bank', None,
         None, None),
        ('info', 'ClearInteriorDimensionsDisplay', u'Clear', None,
         None, None),
        ('info', 'ExteriorDimensionsDisplay', u'Exterior', None,
         None, None),
    )),
    ('doors', u'Doors', False, (
        ('combo', 'DisplayDoorFamily', u'Display door family', None,
         u'The door family placed for every glass display door', None),
        ('combo', 'EntryEnd', u'Entry door', None,
         u'The end wall with the walk-in door', 'L'),
        ('check', 'BeerCave', u'Beer cave', u'Walk-in beer cave where the wings meet',
         u"The corner where the two wings meet becomes a room customers walk into: two partition panels close it off from the stock side, and a 36 in customer door opens to the sales floor (in wing 1's front, beside the corner). Wing 1's display doors start past it.", 'L'),
        ('combo', 'SideDoor', u'Entry door', None,
         u'The side wall with the walk-in entry door. None: the way in is an end display door', 'rect'),
        ('check', 'FixEntry', u'Entry door end', u'Keep it where I set it',
         u'Off: the tool tries both ends of every wall of the room (an L: both wings) and takes what gives the best cooler. Choosing the entry door turns this on.', None),
        ('combo', 'AccessDoor', u'Access without it', None,
         u'Used only when Entry door is None: this end display door is made 36 in wide as the way in, and the shelving unit behind it is on casters. On an L it is the door at the free end of wing 1.', 'rect'),
        ('anchor', 'EntryAt', u'Entry door place', {"along": u"To its centre", "back": None, "ends": "entry"},
         u'Where the walk-in entry door sits in its wall: where the tool puts it, or its centre this far from the front or the back corner of the box. It stays clear of the corners.', None),
        ('combo', 'SideDoorFamily', u'Entry door family', None,
         u'The door family of the walk-in entry door', None),
    )),
    ('shelving', u'Shelving', False, (
        ('check', 'AddBackShelving', u'Back wall', u'Open wire shelving',
         u'Open wire shelving along the back wall', None),
        ('check', 'AddDoorShelving', u'Behind doors', u'Camshelving, one per door',
         u'One Camshelving unit behind each display door, loaded from the stock side', None),
        ('combo', 'ShelfDepth', u'Depth', None,
         u'Depth of the shelving behind the doors', None),
        ('combo', 'ShelfHeight', u'Height', None,
         u'Height of the shelving posts. It has to fit under the ceiling', None),
        ('combo', 'ShelfMix', u'Shelves', None,
         u'How many shelves a unit has, and of what kind', None),
        ('info', 'DoorShelvingDisplay', u'Model', None,
         None, None),
    )),
    ('lighting', u'Lighting and power', False, (
        ('check', 'AddLights', u'Ceiling lights', u'Vapor-tight lights',
         u'Vapor-tight ceiling lights. Food Code 6-303.11: 10 footcandles in a walk-in', None),
        ('combo', 'LightingFamily', u'Light family', None,
         u'The lighting fixture family of the ceiling lights', None),
        ('combo', 'LightSpacing', u'Light level', None,
         u'Footcandles on the floor: sets how many ceiling lights are placed (estimate for a 4 ft, 4,000 lm vapor-tight fixture; the Food Code asks for 10 fc).', None),
        ('check', 'CreateCircuit', u'', u'Circuit the ceiling lights',
         u'Put the ceiling lights on a circuit of the nearest panel', None),
        ('check', 'AddDoorLights', u'Door lights', u'Vertical light at each mullion',
         u'A vertical LED light at each mullion of the door bank', None),
        ('combo', 'DoorLightingFamily', u'Door light family', None,
         u'The lighting fixture family of the door lights', None),
        ('check', 'CreateDoorLightCircuit', u'', u'Circuit the door lights',
         u'Put the door lights on a circuit of the nearest panel', None),
        ('check', 'AddDoorOutlets', u'Box-top outlets', u'Receptacles for the door lights',
         u'Receptacles on top of the box that the door lights plug into', None),
        ('combo', 'ReceptacleFamily', u'Receptacle family', None,
         u'The receptacle family placed on top of the box', None),
        ('text', 'LightsPerOutlet', u'Lights per outlet', None,
         u'How many door lights one box-top receptacle feeds', None),
        ('info', 'EstimatedLightCountDisplay', u'Count', None,
         None, None),
    )),
    ('refrigeration', u'Refrigeration', True, (
        ('combo', 'BoxType', u'Box type', None,
         u'Cooler (35 \xb0F) or freezer (-10 \xb0F): sets the panels, the floor and the equipment', None),
        ('combo', 'Product', u'Product', None,
         u'What is stored: sets the product load', None),
        ('combo', 'Usage', u'Door use', None,
         u'How often the doors are opened: sets the air that comes in', None),
        ('combo', 'FrontExposure', u'Front faces', None,
         u'Display-door wall; also the air that comes in', None),
        ('combo', 'BackExposure', u'Back faces', None,
         u'The space behind the back wall: its temperature is the heat the wall takes', None),
        ('combo', 'SideExposure', u'Sides face', None,
         u'The space beside the side walls', None),
        ('combo', 'CeilingExposure', u'Above ceiling', None,
         u'The space above the ceiling panels', None),
        ('combo', 'FloorExposure', u'Below floor', None,
         u'What is under the floor', None),
        ('text', 'ExteriorDesignF', u'Outdoor design (\xb0F)', None,
         u'Summer outdoor design temperature, for walls that face outdoors', None),
        ('text', 'RoofAmbientF', u'Roof ambient (\xb0F)', None,
         u'Condensing-unit design ambient on the roof: the outdoor design plus 10\xb0F for the sun on the roof', None),
        ('info', 'ClimateText', None, None,
         u"Outdoor design and Roof ambient are filled from the nearest city to the project's site (Manage > Location), from a table of typical design temperatures. Type your own values to change them.", None),
        ('text', 'LightHours', u'Lights on (h/day)', None,
         u'Hours a day the lights are on: part of the load', None),
        ('text', 'SafetyPct', u'Safety factor (%)', None,
         u'Added to the calculated load. 10 % is usual', None),
        ('text', 'MaxEvaporators', u'Max. unit coolers', None,
         u'The most unit coolers the load may be split over', None),
        ('combo', 'Refrigerant', u'Refrigerant', None,
         u'EPA Technology Transitions (40 CFR 84): GWP under 150 or 300 for new systems, by charge', None),
        ('check', 'AddEquipment', u'Equipment', u'Model unit cooler and roof condensing unit',
         u'Model the unit cooler(s) in the box and the condensing unit on the roof', None),
        ('check', 'AddLines', u'Pipes', u'Refrigerant lines and condensate drain',
         u'Draw the refrigerant lines to the roof and the condensate drain', None),
        ('combo', 'DrainDrop', u'Drain drop', None,
         u'The unit coolers drain into one line along the back wall; it drops here through a trap, open 6" above the floor. Automatic: the end away from the entry door, inside a cooler, outside a freezer. Left and right are the unit\'s own, seen from outside its doors.', None),
        ('anchor', 'DrainAt', u'Drain drop place', {"along": u"Along the back wall", "back": u"Off the back wall", "ends": "drain"},
         u'Where the drain comes down: where the tool puts it, or this far from the left or right end of the box (seen from outside its doors), to the drop, and this far off the back wall (inside or outside the box, as Drain drop says). On an L, it goes on the wing at that end of the box, measured from that wing\'s outer end.', None),
        ('button', 'btnPickSink', u'Floor sink', u'Pick floor sink\u2026',
         u"Pick the floor sink or floor drain in the model that this unit's drain runs to. The drain comes down at the end of the back wall nearest to it and its open end stops over the sink. Without a pick, the nearest floor sink in the model is used.", None),
        ('check', 'AddClearances', u'Clearances', u'Clearance zones',
         u'Aisle, air space behind the unit cooler, service space around the condensing unit. The Clearances button on the ribbon hides or shows them.', None),
        ('text', 'RoofElevationFt', u'Roof elevation (ft)', None,
         u'Height of the roof above the cooler level, for the condensing unit. Blank: aligned with the roof level, else a roof modelled above the box, else 10 ft above the box. The tool makes a reference plane there; align it with the roof later and the unit follows.', None),
    )),
    ('electrical', u'Electrical service', False, (
        ('combo', 'Voltage', u'Condensing unit', None,
         u'Supply of the condensing unit: sets its circuit, breaker and wire', None),
    )),
)


ANCHOR_ENDS = {"entry": [("front", u"From the front corner"), ("back", u"From the back corner")],
               "drain": [("left", u"From the left end"), ("right", u"From the right end")]}


def rows():
    """Every (category key, kind, name) of SPEC."""
    return [(cat[0], r[0], r[1]) for cat in SPEC for r in cat[3]]


def attr(kind, name):
    """The view model attribute a row shows."""
    return "Selected" + name if kind == "combo" else name     # an anchor: the attribute itself


class View(object):
    """The built form: .form (odishared.ui.form.Form: cats, ctl), and refresh(vm)."""

    def __init__(self, form):
        self.form = form
        self.infos = []                  # (key, label, attribute)
        self.shape_rows = []             # (row Border, "L" | "rect" | "free")

    def refresh(self, vm):
        """The view model in the controls, the lines it works out, and the rows of its shape."""
        from System.Windows import Visibility
        self.form.load()
        for key, label, name in self.infos:
            try:
                v = getattr(vm, name)
            except Exception:
                v = u""
            self.form.say(key, u"{0}: {1}".format(label, v) if label else u"{0}".format(v))
        l = bool(vm.IsL)
        for border, when in self.shape_rows:
            border.Visibility = Visibility.Visible if (
                vm.room_ref is None if when == "free" else (when == "L") == l) else Visibility.Collapsed

    def open_cats(self):
        return dict((k, bool(ex.IsExpanded)) for k, ex in self.form.cats.items())


def build(win, vm, panel, room_panel, on_button=None, open_cats=None):
    """Build the settings of vm into panel (the categories) and room_panel (the rows of the Room category, which the
    window owns). open_cats: {category key: expanded} of the form this one replaces."""
    import clr
    clr.AddReference("PresentationFramework")
    from System.Windows import HorizontalAlignment, TextWrapping
    from System.Windows.Controls import Button, CheckBox, ComboBox, TextBlock, TextBox
    from odishared.ui import form as FM

    panel.Children.Clear()
    room_panel.Children.Clear()
    def changed():                                      # the kit's own rows (anchors) store on a change
        for _ld, st in f.fields:
            if st is not None:
                st()
    f = FM.Form(win, panel, changed)
    view = View(f)
    open_cats = open_cats or {}

    def combo(name, label, tip):
        cb = ComboBox()
        FM.fill(cb, [(o, o.Label) for o in getattr(vm, name + "Options")])
        f.row(label, cb, tip)

        def load():
            now = getattr(vm, "Selected" + name)
            for i in range(cb.Items.Count):
                if cb.Items[i].Key is now:
                    cb.SelectedIndex = i
                    return
            cb.SelectedIndex = -1

        def picked(s, e):
            if not f.filling and cb.SelectedItem is not None:
                setattr(vm, "Selected" + name, cb.SelectedItem.Key)
        cb.SelectionChanged += picked
        f.fields.append((load, None))
        return cb

    def text(name, label, tip):
        b = TextBox()
        f.row(label, b, tip)

        def load():
            v = u"{0}".format(getattr(vm, name))
            if b.Text != v:
                b.Text = v

        def typed(s, e):
            if not f.filling:
                setattr(vm, name, b.Text)
        b.TextChanged += typed
        f.fields.append((load, None))
        return b

    def check(name, label, content, tip):
        c = CheckBox()
        tb = TextBlock()
        tb.Text = content
        tb.TextWrapping = TextWrapping.Wrap
        c.Content = tb
        f.row(label or u"", c, tip)

        def load():
            c.IsChecked = bool(getattr(vm, name))

        def clicked(s, e):
            if not f.filling:
                setattr(vm, name, bool(c.IsChecked))
        c.Click += clicked
        f.fields.append((load, None))
        return c

    for key, title, is_open, the_rows in SPEC:
        if title is None:
            f.body = room_panel
        else:
            f.cat(key, title, open_cats.get(key, is_open))
        for kind, name, label, content, tip, when in the_rows:
            if kind == "combo":
                ctl = combo(name, label, tip)
            elif kind == "text":
                ctl = text(name, label, tip)
            elif kind == "check":
                ctl = check(name, label, content, tip)
            elif kind == "anchor":
                ctl = f.anchor(lambda: vm, name, label, along=content["along"], back=content["back"],
                               ends=ANCHOR_ENDS[content["ends"]], tip=tip)
            elif kind == "info":
                ctl = None
                border = f.info(name).Parent
                view.infos.append((name, label, name))
            else:
                ctl = Button()
                ctl.Content = content
                ctl.HorizontalAlignment = HorizontalAlignment.Left
                f.row(label, ctl, tip)
                if on_button is not None:
                    on_button(name, ctl)
            if ctl is not None:
                f.ctl[name] = ctl
                border = ctl.Parent.Parent                  # control > the row's Grid > its Border
            if when:
                view.shape_rows.append((border, when))
    view.refresh(vm)
    return view
