# -*- coding: utf-8 -*-
"""
MVVM ViewModel and standard product catalog data for the Walk-In Cooler window.
Compatible with IronPython 2.7 (pyRevit) and CPython 3 (unit tests).

WalkinCoolerViewModel: the box, doors, shelving and lighting settings the builder uses.
CoolerAppViewModel: adds the refrigeration / electrical design inputs the engine uses (loadcalc, rules).
"""

import math

try:
    import clr
    clr.AddReference("System")
    from System.ComponentModel import INotifyPropertyChanged, PropertyChangedEventArgs
    _HAS_WPF_INPC = True
except Exception:
    INotifyPropertyChanged = object
    PropertyChangedEventArgs = None
    _HAS_WPF_INPC = False


class ViewModelBase(INotifyPropertyChanged):
    """Base ViewModel implementing INotifyPropertyChanged."""

    def __init__(self):
        self._property_changed_handlers = []

    def add_PropertyChanged(self, handler):
        if handler not in self._property_changed_handlers:
            self._property_changed_handlers.append(handler)

    def remove_PropertyChanged(self, handler):
        if handler in self._property_changed_handlers:
            self._property_changed_handlers.remove(handler)

    def OnPropertyChanged(self, prop_name):
        if not self._property_changed_handlers:
            return
        args = PropertyChangedEventArgs(prop_name) if PropertyChangedEventArgs is not None else prop_name
        for handler in list(self._property_changed_handlers):
            try:
                handler(self, args)
            except Exception:
                pass


BUILTIN_DOOR_LIGHT_FAMILY = "ODI - Cooler Door Light"   # walkincooler.doorlight_family.FAMILY_NAME
BUILTIN_DOOR_LIGHT_LABEL = BUILTIN_DOOR_LIGHT_FAMILY + " (linear LED, sized to the door)"


class CatalogOption(object):
    """Simple bindable catalog option item."""

    def __init__(self, label, **kwargs):
        self.Label = label
        for key, value in kwargs.items():
            setattr(self, key, value)

    @property
    def available(self):
        """A family type in the project, or one the tool loads or builds when the cooler is placed."""
        return bool(getattr(self, "symbol_id", None) is not None or getattr(self, "builtin", False)
                    or getattr(self, "resource", None))

    def __repr__(self):
        return "<CatalogOption {0}>".format(self.Label)


# Standard commercial glass display door dimensions (Anthony International & Styleline/Ardco)
def _door_size(label, w_in, h_in):
    """A display door: width_in / height_in are the leaf (what the vendor calls the door size); width_ft is the
    centre-to-centre spacing of the doors and height_ft the height of the opening in the cooler wall (catalog)."""
    from walkincooler import catalog as C
    return CatalogOption(label, width_in=w_in, height_in=h_in, width_ft=C.door_pitch_in(w_in) / 12.0,
                         height_ft=(h_in + C.DOOR_HEAD_SILL_IN) / 12.0, leaf_w_ft=w_in / 12.0, leaf_h_ft=h_in / 12.0)


STANDARD_DOOR_SIZES = [
    _door_size('24" x 67" — Anthony/Styleline Low Profile', 24.0, 67.0),
    _door_size('24" x 75" — Anthony/Styleline Narrow', 24.0, 75.0),
    _door_size('24" x 79" — Anthony Tall Narrow', 24.0, 79.0),
    _door_size('26" x 75" — Styleline/Ardco Standard', 26.0, 75.0),
    _door_size('28" x 75" — Anthony Medium', 28.0, 75.0),
    _door_size('30" x 67" — Anthony Low Profile', 30.0, 67.0),
    _door_size('30" x 72" — Styleline Standard', 30.0, 72.0),
    _door_size('30" x 75" — Anthony/Styleline Standard (Most Common)', 30.0, 75.0),
    _door_size('30" x 79" — Anthony Tall Merchandising', 30.0, 79.0),
    _door_size('30" x 80" — Styleline/Ardco Tall', 30.0, 80.0),
    _door_size('36" x 75" — Wide / ADA Specialty', 36.0, 75.0),
    _door_size('36" x 79" — Wide Tall Specialty', 36.0, 79.0),
]

PANEL_THICKNESS_OPTIONS = [
    CatalogOption('4" urethane (R-32 labelled)', thickness_in=4.0, thickness_ft=4.0 / 12.0),
    CatalogOption('5" urethane (R-40 labelled)', thickness_in=5.0, thickness_ft=5.0 / 12.0),
    CatalogOption('6" urethane (R-48 labelled)', thickness_in=6.0, thickness_ft=6.0 / 12.0),
]

CEILING_HEIGHT_OPTIONS = [
    CatalogOption("7'-0\" (Standard Low)", height_ft=7.0),
    CatalogOption("8'-0\" (Standard)", height_ft=8.0),
    CatalogOption("9'-0\" (Standard High)", height_ft=9.0),
]

FIXTURE_LUMENS, LIGHT_CU, LIGHT_LLF = 4000.0, 0.60, 0.80       # as catalog.BOX_LIGHT_LUMENS, LIGHT_CU, LIGHT_LLF


def _light_level(label, fc):
    """Ceiling lights by illumination: spacing_ft is the side of the square one fixture lights to fc footcandles."""
    return CatalogOption(label, fc=fc, spacing_ft=math.sqrt(FIXTURE_LUMENS * LIGHT_CU * LIGHT_LLF / fc))


def light_lumens(s):
    """Lumens of one ceiling fixture of design s: the chosen family type's, 4,000 when it does not say."""
    return float(getattr(getattr(s, "SelectedLightingFamily", None), "lumens", None) or FIXTURE_LUMENS)


def light_spacing(s):
    """Side of the square one fixture of design s lights to the chosen level."""
    return math.sqrt(light_lumens(s) * LIGHT_CU * LIGHT_LLF / s.SelectedLightSpacing.fc)


def light_length(s):
    return float(getattr(getattr(s, "SelectedLightingFamily", None), "length_ft", None) or 4.0)


LIGHT_SPACING_OPTIONS = [
    _light_level("10 fc (code minimum)", 10.0),
    _light_level("20 fc (Standard)", 20.0),
    _light_level("30 fc", 30.0),
    _light_level("50 fc (bright)", 50.0),
]

HINGE_SIDE_OPTIONS = [
    CatalogOption('Left Hinge Side (1\'-6" Left / 1\'-0" Right)', left_ft=1.5, right_ft=1.0),
    CatalogOption('Right Hinge Side (1\'-0" Left / 1\'-6" Right)', left_ft=1.0, right_ft=1.5),
]

SIDE_DOOR_OPTIONS = [
    CatalogOption("Left Wall (Centered)", wall="Left"),
    CatalogOption("Right Wall (Centered)", wall="Right"),
    CatalogOption("None", wall=None),
]

MIN_CLEAR_DEPTH_FT = 7.5  # 7'-6" minimum clear interior depth

# Door-frame allowance added to (doors x door spacing) so every door panel is equal:
# border mullion + border mullion - interior mullion. 0 for the cooler door frame (each jamb is half a mullion, so
# the bank is doors x spacing); the script overrides it from the actual curtain wall type via
# WalkinCoolerViewModel.FrameExtraFt.
DEFAULT_FRAME_EXTRA_FT = 0.0

# One box-top outlet per this many door mullion lights (lights plug into it).
DEFAULT_LIGHTS_PER_OUTLET = 8


# Cambro Camshelving Premium (stationary starter units) placed behind the doors.
# Cambro's "Width" is the front-to-back depth.
SHELF_DEPTH_OPTIONS = [
    CatalogOption('18" Deep', depth_in=18),
    CatalogOption('21" Deep', depth_in=21),
    CatalogOption('24" Deep', depth_in=24),
]
SHELF_HEIGHT_OPTIONS = [
    CatalogOption('64" High', height_in=64),
    CatalogOption('72" High', height_in=72),
    CatalogOption('84" High', height_in=84),
]
SHELF_MIX_OPTIONS = [
    CatalogOption("4 Shelves - All Vented (V4)", code="V4"),
    CatalogOption("4 Shelves - 3 Vented + 1 Solid (VS4)", code="VS4"),
    CatalogOption("5 Shelves - All Vented (V5)", code="V5"),
    CatalogOption("5 Shelves - 4 Vented + 1 Solid (VS5)", code="VS5"),
]
CAMSHELVING_LENGTHS_IN = (24, 30, 36, 42, 48, 54, 60, 72)


def door_shelf_length_in(door_width_in):
    """Longest Camshelving length that fits one door opening (min 24")."""
    fits = [l for l in CAMSHELVING_LENGTHS_IN if l <= door_width_in + 1e-6]
    return fits[-1] if fits else CAMSHELVING_LENGTHS_IN[0]


def outlet_count(door_light_count, lights_per_outlet):
    """Number of box-top outlets needed for door_light_count lights."""
    if door_light_count <= 0 or not lights_per_outlet or lights_per_outlet <= 0:
        return 0
    return int(math.ceil(door_light_count / float(lights_per_outlet)))


def format_feet_inches(feet_val):
    """Format decimal feet as feet-inches to the nearest 1/8" (e.g. 27'-8 1/2")."""
    if feet_val is None or feet_val < 0:
        return "0'-0\""
    total_eighths = int(round(feet_val * 96.0))
    feet = total_eighths // 96
    rem = total_eighths % 96
    inches = rem // 8
    eighths = rem % 8
    if eighths == 0:
        return "{0}'-{1}\"".format(feet, inches)
    num, den = eighths, 8
    while num % 2 == 0:
        num //= 2
        den //= 2
    return "{0}'-{1} {2}/{3}\"".format(feet, inches, num, den)


FIXTURE_RUN_FT = 4.5        # a 4 ft fixture and the gap to the next one in its row


def compute_light_offsets(interior_width_ft, interior_depth_ft, spacing_ft, band=None, run_ft=FIXTURE_RUN_FT,
                          span=None):
    """
    Vapor-tight fixture (x, y) offsets from the interior box corner (0, 0).
    As many fixtures as light the floor to the chosen level (one per spacing_ft x spacing_ft of floor). They run end to
    end along the width (the door wall), in as few rows as hold them, and the rows are over the aisle: band is the
    aisle's (y0, y1), the whole depth when there is none. span: the (x0, x1) of the width the rows may use (the
    end where a unit cooler hangs is left free). The count is for the whole floor.
    """
    if interior_width_ft <= 0.5 or interior_depth_ft <= 0.5 or spacing_ft <= 0.5:
        return []

    n = max(1, int(math.ceil(interior_width_ft * interior_depth_ft / (spacing_ft * spacing_ft) - 1e-6)))
    x0, x1 = span if span and span[1] - span[0] > run_ft else (0.0, interior_width_ft)
    per_row = max(1, int((x1 - x0) // run_ft))
    ny = max(1, int(math.ceil(n / float(per_row))))
    nx = max(1, int(math.ceil(n / float(ny))))
    y0, y1 = band if band and band[1] - band[0] > 0.5 else (0.0, interior_depth_ft)
    if ny * 1.0 > y1 - y0:                              # more rows than the aisle holds a foot apart: the whole depth
        y0, y1 = 0.0, interior_depth_ft

    step_x = (x1 - x0) / float(nx)
    step_y = (y1 - y0) / float(ny)

    points = []
    for iy in range(ny):
        py = y0 + (iy + 0.5) * step_y
        for ix in range(nx):
            px = x0 + (ix + 0.5) * step_x
            points.append((px, py))
    return points


class WalkinCoolerViewModel(ViewModelBase):
    """ViewModel for configuring a Walk-In Cooler assembly."""

    def __init__(
        self,
        lighting_families=None,
        side_door_families=None,
        display_door_families=None,
        receptacle_families=None,
        is_update_mode=False,
        initial_status=None,
    ):
        super(WalkinCoolerViewModel, self).__init__()
        self._is_update_mode = bool(is_update_mode)

        self._door_size_options = list(STANDARD_DOOR_SIZES)
        # Default to 30" x 75" (index 7)
        self._selected_door_size = self._door_size_options[7]

        self._door_count = "5"
        self._clear_depth_ft = "8.0"
        self._frame_extra_ft = DEFAULT_FRAME_EXTRA_FT

        self._panel_thickness_options = list(PANEL_THICKNESS_OPTIONS)
        # Default to 5" (index 1)
        self._selected_panel_thickness = self._panel_thickness_options[1]

        self._ceiling_height_options = list(CEILING_HEIGHT_OPTIONS)
        # Default to 8'-0" (index 1)
        self._selected_ceiling_height = self._ceiling_height_options[1]

        self._light_spacing_options = list(LIGHT_SPACING_OPTIONS)
        # Default to 8'-0" O.C. (index 1)
        self._selected_light_spacing = self._light_spacing_options[1]

        self._hinge_side_options = list(HINGE_SIDE_OPTIONS)
        # Default to Left Hinge Side (1'-6" Left / 1'-0" Right)
        self._selected_hinge_side = self._hinge_side_options[0]

        self._side_door_options = list(SIDE_DOOR_OPTIONS)
        # Default to Left Wall (Centered)
        self._selected_side_door = self._side_door_options[0]

        if side_door_families:
            self._side_door_family_options = list(side_door_families)
        else:
            self._side_door_family_options = [
                CatalogOption("Walk_in_Door-ELT_Custom_Coolers-Single_Swing-Left_Hinge", symbol_id=None)
            ]
        self._selected_side_door_family = self._select_default_lighting_family(
            self._side_door_family_options,
            ("walk_in_door-elt", "left_hinge", "cooler", "door"),
        )

        if display_door_families:
            self._display_door_family_options = list(display_door_families)
        else:
            self._display_door_family_options = [
                CatalogOption("Door CW - Single - Cooler Door", symbol_id=None)
            ]
        self._selected_display_door_family = self._select_default_lighting_family(
            self._display_door_family_options,
            ("door cw - single - cooler door", "cooler", "door cw"),
        )

        self._add_back_shelving = True

        # Camshelving units behind the display doors (one per door).
        # Default CPU243072V4: 24" deep x 30" long x 72" high, 4 vented shelves.
        self._add_door_shelving = True
        self._shelf_depth_options = list(SHELF_DEPTH_OPTIONS)
        self._selected_shelf_depth = self._shelf_depth_options[2]
        self._shelf_height_options = list(SHELF_HEIGHT_OPTIONS)
        self._selected_shelf_height = self._shelf_height_options[1]
        self._shelf_mix_options = list(SHELF_MIX_OPTIONS)
        self._selected_shelf_mix = self._shelf_mix_options[0]
        self._add_lights = True
        self._create_circuit = True
        self._add_door_lights = True
        self._create_door_light_circuit = True

        # Box-top outlets feeding the door mullion lights (surface-mounted on
        # top of the insulated ceiling, above the door bank).
        self._add_door_outlets = True
        self._lights_per_outlet = str(DEFAULT_LIGHTS_PER_OUTLET)
        if receptacle_families:
            self._receptacle_family_options = list(receptacle_families)
        else:
            self._receptacle_family_options = [
                CatalogOption("None found in project (Load a Duplex Receptacle)", symbol_id=None)
            ]
        self._selected_receptacle_family = self._select_default_lighting_family(
            self._receptacle_family_options,
            ("duplex receptacle : standard", "duplex", "receptacle", "outlet"),
        )

        # The built-in ODI door light (walkincooler.doorlight_family) is always offered first: it is loaded or
        # built on Place, sized to the door. Its loaded types are not listed again.
        builtin_door_light = CatalogOption(BUILTIN_DOOR_LIGHT_LABEL, symbol_id=None, builtin=True)
        others = [o for o in (lighting_families or []) if not o.Label.startswith(BUILTIN_DOOR_LIGHT_FAMILY)]
        if others:
            self._lighting_family_options = list(others)
        else:
            self._lighting_family_options = [
                CatalogOption("None found in project (Load Vapor-Tight fixture)", symbol_id=None)
            ]
        self._door_lighting_family_options = [builtin_door_light] + list(others)
        self._selected_lighting_family = self._select_default_lighting_family(
            self._lighting_family_options,
            ("wtz", "vapor", "vaportight", "vapor-tight", "cooler", "wet", "led"),
        )
        self._selected_door_lighting_family = builtin_door_light

        if initial_status:
            self._status_text = initial_status
        elif self._is_update_mode:
            self._status_text = "Updating selected Walk-In Cooler layout (preserving orientation)."
        else:
            self._status_text = "Configure Walk-In Cooler specifications and click Place."

    @staticmethod
    def _select_default_lighting_family(options, keywords=None):
        """Prefer a matching lighting family if present."""
        if keywords is None:
            keywords = ("wtz", "vapor", "vaportight", "vapor-tight", "cooler", "strip", "wet", "led")
        for kw in keywords:
            for opt in options:
                label_lower = getattr(opt, "Label", "").lower()
                if kw in label_lower:
                    return opt
        return options[0] if options else None

    def _notify_summary_changed(self):
        for prop in (
            "DoorBankWidthDisplay",
            "ClearInteriorDimensionsDisplay",
            "ExteriorDimensionsDisplay",
            "EstimatedLightCountDisplay",
            "ValidationMessage",
            "HasValidationMessage",
            "CanCreate",
        ):
            self.OnPropertyChanged(prop)

    # --- Catalog Collections ---

    @property
    def DoorSizeOptions(self):
        return self._door_size_options

    @property
    def PanelThicknessOptions(self):
        return self._panel_thickness_options

    @property
    def CeilingHeightOptions(self):
        return self._ceiling_height_options

    @property
    def LightSpacingOptions(self):
        return self._light_spacing_options

    @property
    def LightingFamilyOptions(self):
        return self._lighting_family_options

    @property
    def HingeSideOptions(self):
        return self._hinge_side_options

    @property
    def SideDoorOptions(self):
        return self._side_door_options

    @property
    def SideDoorFamilyOptions(self):
        return self._side_door_family_options

    @property
    def DisplayDoorFamilyOptions(self):
        return self._display_door_family_options

    @property
    def DoorLightingFamilyOptions(self):
        return self._door_lighting_family_options

    # --- User Selections ---

    @property
    def SelectedDoorSize(self):
        return self._selected_door_size

    @SelectedDoorSize.setter
    def SelectedDoorSize(self, value):
        if value is not None and value != self._selected_door_size:
            self._selected_door_size = value
            self.OnPropertyChanged("SelectedDoorSize")
            self.OnPropertyChanged("DoorShelvingDisplay")
            self._notify_summary_changed()

    @property
    def DoorCount(self):
        return self._door_count

    @DoorCount.setter
    def DoorCount(self, value):
        str_val = "" if value is None else str(value)
        if str_val != self._door_count:
            self._door_count = str_val
            self.OnPropertyChanged("DoorCount")
            self._notify_summary_changed()

    @property
    def ClearDepthFt(self):
        return self._clear_depth_ft

    @ClearDepthFt.setter
    def ClearDepthFt(self, value):
        str_val = "" if value is None else str(value)
        if str_val != self._clear_depth_ft:
            self._clear_depth_ft = str_val
            self.OnPropertyChanged("ClearDepthFt")
            self._notify_summary_changed()

    @property
    def SelectedPanelThickness(self):
        return self._selected_panel_thickness

    @SelectedPanelThickness.setter
    def SelectedPanelThickness(self, value):
        if value is not None and value != self._selected_panel_thickness:
            self._selected_panel_thickness = value
            self.OnPropertyChanged("SelectedPanelThickness")
            self._notify_summary_changed()

    @property
    def SelectedCeilingHeight(self):
        return self._selected_ceiling_height

    @SelectedCeilingHeight.setter
    def SelectedCeilingHeight(self, value):
        if value is not None and value != self._selected_ceiling_height:
            self._selected_ceiling_height = value
            self.OnPropertyChanged("SelectedCeilingHeight")
            self._notify_summary_changed()

    @property
    def SelectedLightSpacing(self):
        return self._selected_light_spacing

    @SelectedLightSpacing.setter
    def SelectedLightSpacing(self, value):
        if value is not None and value != self._selected_light_spacing:
            self._selected_light_spacing = value
            self.OnPropertyChanged("SelectedLightSpacing")
            self._notify_summary_changed()

    @property
    def SelectedHingeSide(self):
        return self._selected_hinge_side

    @SelectedHingeSide.setter
    def SelectedHingeSide(self, value):
        if value is not None and value != self._selected_hinge_side:
            self._selected_hinge_side = value
            self.OnPropertyChanged("SelectedHingeSide")
            self._notify_summary_changed()

    @property
    def SelectedSideDoor(self):
        return self._selected_side_door

    @SelectedSideDoor.setter
    def SelectedSideDoor(self, value):
        if value is not None and value != self._selected_side_door:
            self._selected_side_door = value
            self.OnPropertyChanged("SelectedSideDoor")
            self._notify_summary_changed()

    @property
    def SelectedSideDoorFamily(self):
        return self._selected_side_door_family

    @SelectedSideDoorFamily.setter
    def SelectedSideDoorFamily(self, value):
        if value is not None and value != self._selected_side_door_family:
            self._selected_side_door_family = value
            self.OnPropertyChanged("SelectedSideDoorFamily")

    @property
    def SelectedDisplayDoorFamily(self):
        return self._selected_display_door_family

    @SelectedDisplayDoorFamily.setter
    def SelectedDisplayDoorFamily(self, value):
        if value is not None and value != self._selected_display_door_family:
            self._selected_display_door_family = value
            self.OnPropertyChanged("SelectedDisplayDoorFamily")

    @property
    def AddBackShelving(self):
        return self._add_back_shelving

    @AddBackShelving.setter
    def AddBackShelving(self, value):
        bool_val = bool(value)
        if bool_val != self._add_back_shelving:
            self._add_back_shelving = bool_val
            self.OnPropertyChanged("AddBackShelving")

    @property
    def AddDoorShelving(self):
        return self._add_door_shelving

    @AddDoorShelving.setter
    def AddDoorShelving(self, value):
        bool_val = bool(value)
        if bool_val != self._add_door_shelving:
            self._add_door_shelving = bool_val
            self.OnPropertyChanged("AddDoorShelving")
            self._notify_summary_changed()

    @property
    def ShelfDepthOptions(self):
        return self._shelf_depth_options

    @property
    def SelectedShelfDepth(self):
        return self._selected_shelf_depth

    @SelectedShelfDepth.setter
    def SelectedShelfDepth(self, value):
        if value is not None and value != self._selected_shelf_depth:
            self._selected_shelf_depth = value
            self.OnPropertyChanged("SelectedShelfDepth")
            self.OnPropertyChanged("DoorShelvingDisplay")
            self._notify_summary_changed()

    @property
    def ShelfHeightOptions(self):
        return self._shelf_height_options

    @property
    def SelectedShelfHeight(self):
        return self._selected_shelf_height

    @SelectedShelfHeight.setter
    def SelectedShelfHeight(self, value):
        if value is not None and value != self._selected_shelf_height:
            self._selected_shelf_height = value
            self.OnPropertyChanged("SelectedShelfHeight")
            self.OnPropertyChanged("DoorShelvingDisplay")
            self._notify_summary_changed()

    @property
    def ShelfMixOptions(self):
        return self._shelf_mix_options

    @property
    def SelectedShelfMix(self):
        return self._selected_shelf_mix

    @SelectedShelfMix.setter
    def SelectedShelfMix(self, value):
        if value is not None and value != self._selected_shelf_mix:
            self._selected_shelf_mix = value
            self.OnPropertyChanged("SelectedShelfMix")
            self.OnPropertyChanged("DoorShelvingDisplay")

    def get_door_shelf_spec(self):
        """(depth_in, length_in, height_in, code) for the units behind the doors."""
        door_w_in = self._selected_door_size.width_in if self._selected_door_size else 30.0
        return (
            self._selected_shelf_depth.depth_in,
            door_shelf_length_in(door_w_in),
            self._selected_shelf_height.height_in,
            self._selected_shelf_mix.code,
        )

    @property
    def DoorShelvingDisplay(self):
        d, l, h, code = self.get_door_shelf_spec()
        return "CPU{0:02d}{1:02d}{2:02d}{3} - {1}\" long to match each door, one unit per door".format(d, l, h, code)

    @property
    def AddLights(self):
        return self._add_lights

    @AddLights.setter
    def AddLights(self, value):
        bool_val = bool(value)
        if bool_val != self._add_lights:
            self._add_lights = bool_val
            self.OnPropertyChanged("AddLights")
            self._notify_summary_changed()

    @property
    def CreateCircuit(self):
        return self._create_circuit

    @CreateCircuit.setter
    def CreateCircuit(self, value):
        bool_val = bool(value)
        if bool_val != self._create_circuit:
            self._create_circuit = bool_val
            self.OnPropertyChanged("CreateCircuit")

    @property
    def SelectedLightingFamily(self):
        return self._selected_lighting_family

    @SelectedLightingFamily.setter
    def SelectedLightingFamily(self, value):
        if value != self._selected_lighting_family:
            self._selected_lighting_family = value
            self.OnPropertyChanged("SelectedLightingFamily")
            self._notify_summary_changed()

    @property
    def AddDoorLights(self):
        return self._add_door_lights

    @AddDoorLights.setter
    def AddDoorLights(self, value):
        bool_val = bool(value)
        if bool_val != self._add_door_lights:
            self._add_door_lights = bool_val
            self.OnPropertyChanged("AddDoorLights")
            self._notify_summary_changed()

    @property
    def CreateDoorLightCircuit(self):
        return self._create_door_light_circuit

    @CreateDoorLightCircuit.setter
    def CreateDoorLightCircuit(self, value):
        bool_val = bool(value)
        if bool_val != self._create_door_light_circuit:
            self._create_door_light_circuit = bool_val
            self.OnPropertyChanged("CreateDoorLightCircuit")

    @property
    def SelectedDoorLightingFamily(self):
        return self._selected_door_lighting_family

    @SelectedDoorLightingFamily.setter
    def SelectedDoorLightingFamily(self, value):
        if value != self._selected_door_lighting_family:
            self._selected_door_lighting_family = value
            self.OnPropertyChanged("SelectedDoorLightingFamily")
            self._notify_summary_changed()

    @property
    def ReceptacleFamilyOptions(self):
        return self._receptacle_family_options

    @property
    def SelectedReceptacleFamily(self):
        return self._selected_receptacle_family

    @SelectedReceptacleFamily.setter
    def SelectedReceptacleFamily(self, value):
        if value != self._selected_receptacle_family:
            self._selected_receptacle_family = value
            self.OnPropertyChanged("SelectedReceptacleFamily")
            self._notify_summary_changed()

    @property
    def AddDoorOutlets(self):
        return self._add_door_outlets

    @AddDoorOutlets.setter
    def AddDoorOutlets(self, value):
        bool_val = bool(value)
        if bool_val != self._add_door_outlets:
            self._add_door_outlets = bool_val
            self.OnPropertyChanged("AddDoorOutlets")
            self._notify_summary_changed()

    @property
    def LightsPerOutlet(self):
        return self._lights_per_outlet

    @LightsPerOutlet.setter
    def LightsPerOutlet(self, value):
        str_val = "" if value is None else str(value)
        if str_val != self._lights_per_outlet:
            self._lights_per_outlet = str_val
            self.OnPropertyChanged("LightsPerOutlet")
            self._notify_summary_changed()

    def get_parsed_lights_per_outlet(self):
        try:
            val = int(str(self._lights_per_outlet).strip())
            return val if val > 0 else None
        except Exception:
            return None

    @property
    def StatusText(self):
        return self._status_text

    @StatusText.setter
    def StatusText(self, value):
        str_val = "" if value is None else str(value)
        if str_val != self._status_text:
            self._status_text = str_val
            self.OnPropertyChanged("StatusText")

    @property
    def FrameExtraFt(self):
        """Mullion allowance (ft) added to the door bank beyond doors x door width."""
        return self._frame_extra_ft

    @FrameExtraFt.setter
    def FrameExtraFt(self, value):
        try:
            val = max(0.0, float(value))
        except Exception:
            return
        if val != self._frame_extra_ft:
            self._frame_extra_ft = val
            self._notify_summary_changed()

    def get_bank_width_ft(self, door_count=None):
        """Door bank (curtain wall) length: doors x door width + frame mullion allowance."""
        n = self.get_parsed_door_count() if door_count is None else door_count
        if not n or not self._selected_door_size:
            return None
        from walkincooler import shape as SH
        extra = 0.0 if SH.is_l(self) else SH.access(self)[1]
        return (n * self._selected_door_size.width_ft) + self._frame_extra_ft + extra

    # --- Parsing & Validation Helpers ---

    def get_parsed_door_count(self):
        try:
            val = int(str(self._door_count).strip())
            return val if val > 0 else None
        except Exception:
            return None

    def get_parsed_clear_depth_ft(self):
        try:
            val = float(str(self._clear_depth_ft).strip())
            return val if val > 0.0 else None
        except Exception:
            return None

    def _validate(self):
        door_count = self.get_parsed_door_count()
        if door_count is None or door_count < 1 or door_count > 50:
            return "Enter a valid number of doors (1 - 50)."

        clear_d = self.get_parsed_clear_depth_ft()
        if clear_d is None or clear_d < MIN_CLEAR_DEPTH_FT:
            return "Clear interior depth must be at least 7.5 ft (7'-6\")."

        door_h = self._selected_door_size.height_ft if self._selected_door_size else 6.25
        ceil_h = self._selected_ceiling_height.height_ft if self._selected_ceiling_height else 8.0
        if ceil_h < door_h + 0.25:
            return "Ceiling height ({0}) must exceed door height ({1}) by at least 3\".".format(
                format_feet_inches(ceil_h), format_feet_inches(door_h)
            )

        if self._add_door_shelving:
            sd, _sl, sh, _code = self.get_door_shelf_spec()
            if sh / 12.0 > ceil_h - (1.0 / 12.0):
                return "Shelving height ({0}\") must fit under the {1} ceiling.".format(sh, format_feet_inches(ceil_h))
            if sd / 12.0 + 3.0 > clear_d:
                return "Clear depth is too shallow for {0}\" deep shelving plus a 3'-0\" aisle.".format(sd)

        if self._add_door_lights and self._add_door_outlets:
            lpo = self.get_parsed_lights_per_outlet()
            if lpo is None or lpo > 50:
                return "Enter valid door lights per outlet (1 - 50)."

        return ""

    # --- Computed Summary Properties ---

    @property
    def DoorBankWidthDisplay(self):
        door_count = self.get_parsed_door_count()
        if not door_count or not self._selected_door_size:
            return "—"
        bank_w = self.get_bank_width_ft(door_count)
        return "{0} ({1} doors @ {2:.0f}\")".format(
            format_feet_inches(bank_w),
            door_count,
            self._selected_door_size.width_in,
        )

    @property
    def ClearInteriorDimensionsDisplay(self):
        door_count = self.get_parsed_door_count()
        clear_d = self.get_parsed_clear_depth_ft()
        if not door_count or not clear_d or not self._selected_door_size or not self._selected_ceiling_height or not self._selected_hinge_side:
            return "—"
        bank_w = self.get_bank_width_ft(door_count)
        clear_w = bank_w + self._selected_hinge_side.left_ft + self._selected_hinge_side.right_ft
        ceil_h = self._selected_ceiling_height.height_ft
        return "{0} W x {1} D x {2} H (Clear)".format(
            format_feet_inches(clear_w),
            format_feet_inches(clear_d),
            format_feet_inches(ceil_h),
        )

    @property
    def ExteriorDimensionsDisplay(self):
        door_count = self.get_parsed_door_count()
        clear_d = self.get_parsed_clear_depth_ft()
        if not door_count or not clear_d or not self._selected_door_size or not self._selected_panel_thickness or not self._selected_ceiling_height or not self._selected_hinge_side:
            return "—"
        bank_w = self.get_bank_width_ft(door_count)
        clear_w = bank_w + self._selected_hinge_side.left_ft + self._selected_hinge_side.right_ft
        panel_t = self._selected_panel_thickness.thickness_ft
        ext_w = clear_w + (2.0 * panel_t)
        ext_d = clear_d + (2.0 * panel_t)
        ceil_h = self._selected_ceiling_height.height_ft
        return "{0} W x {1} D x {2} H (Exterior)".format(
            format_feet_inches(ext_w),
            format_feet_inches(ext_d),
            format_feet_inches(ceil_h),
        )

    @property
    def EstimatedLightCountDisplay(self):
        door_count = self.get_parsed_door_count()
        clear_d = self.get_parsed_clear_depth_ft()
        if not door_count or not clear_d or not self._selected_door_size or not self._selected_light_spacing or not self._selected_hinge_side:
            return "—"

        parts = []
        if self._add_lights:
            clear_w = self.get_bank_width_ft(door_count) + self._selected_hinge_side.left_ft + self._selected_hinge_side.right_ft
            pts = compute_light_offsets(clear_w, clear_d, light_spacing(self), None, light_length(self) + 0.5)
            has_sym = self._selected_lighting_family is not None and self._selected_lighting_family.available
            suffix = "" if has_sym else " (no family)"
            parts.append("{0} ceiling{1}".format(len(pts), suffix))
        else:
            parts.append("Ceiling: Off")

        if self._add_door_lights:
            mullion_count = door_count + 1
            has_door_sym = self._selected_door_lighting_family is not None and self._selected_door_lighting_family.available
            suffix = "" if has_door_sym else " (no family)"
            parts.append("{0} door vertical{1}".format(mullion_count, suffix))
            if self._add_door_outlets:
                n_out = outlet_count(mullion_count, self.get_parsed_lights_per_outlet())
                has_rec = self._selected_receptacle_family is not None and self._selected_receptacle_family.available
                parts.append("{0} box-top outlet(s){1}".format(n_out, "" if has_rec else " (no family)"))
        else:
            parts.append("Doors: Off")

        return "  |  ".join(parts)

    @property
    def ValidationMessage(self):
        return self._validate()

    @property
    def HasValidationMessage(self):
        return bool(self._validate())

    @property
    def CanCreate(self):
        return not bool(self._validate())

    @property
    def ActionButtonText(self):
        return "Update Walk-In Cooler" if self._is_update_mode else "Place Walk-In Cooler"


# ---------------------------------------------------------------------------------------------------------------------
# Refrigeration / electrical design inputs (engine: loadcalc, electrical, rules)
# ---------------------------------------------------------------------------------------------------------------------
def _engine_options():
    from walkincooler import catalog as C
    box = [CatalogOption(C.BOX_TYPES[k].label, key=k) for k in C.BOX_TYPE_ORDER]
    prod = [CatalogOption(C.PRODUCTS[k].label, key=k) for k in C.PRODUCT_ORDER]
    usage = [CatalogOption(C.USAGE[k][0], key=k) for k in ("light", "typical", "heavy")]
    refr = [CatalogOption(u"{0} (GWP {1:,.0f}, {2})".format(k, C.REFRIGERANTS[k][0], C.REFRIGERANTS[k][1]), key=k)
            for k in C.REFRIGERANT_ORDER]
    volt = [CatalogOption(C.VOLTAGES[k].label, key=k) for k in C.VOLTAGE_ORDER]
    exp = []
    for k in ("sales", "conditioned", "kitchen", "unconditioned", "exterior", "plenum", "ceiling_solar", "slab"):
        label, t = C.EXPOSURES[k]
        exp.append(CatalogOption(u"{0} ({1})".format(label, u"{0:.0f} \u00b0F".format(t) if t is not None
                                                     else u"outdoor design"), key=k, temp_f=t))
    return box, prod, usage, refr, volt, exp


DRAIN_DROPS = [CatalogOption(label, key=key) for label, key in (
    (u"Automatic", "auto"), (u"Inside the box, left end", "in_left"), (u"Inside the box, right end", "in_right"),
    (u"Outside the box, left end", "out_left"), (u"Outside the box, right end", "out_right"),
    (u"To a floor sink", "sink"))]


FRONT_MODES = [CatalogOption(u"Aisle in this room", key="aisle"),
               CatalogOption(u"Open to the next space", key="open")]
SHAPES = [CatalogOption(u"Rectangle", key="rect"), CatalogOption(u"L-shape", key="L")]
TURNS = [CatalogOption(u"On the left", key="left"), CatalogOption(u"On the right", key="right")]
DOORS_FACE = [CatalogOption(u"Inside of the L (backs to a corner)", key="inside"),
              CatalogOption(u"Outside of the L", key="outside")]
ENTRY_ENDS = [CatalogOption(u"End of wing 1", key="1"), CatalogOption(u"End of wing 2", key="2"),
              CatalogOption(u"None", key="none")]
ACCESS_DOORS = [CatalogOption(u"Left end door", key="left"), CatalogOption(u"Right end door", key="right")]
PANEL_FINISHES = [CatalogOption(u"White outside", key="white", rgb=(245, 245, 243)),
                  CatalogOption(u"Gray outside", key="gray", rgb=(150, 153, 156)),
                  CatalogOption(u"Black outside", key="black", rgb=(38, 38, 40))]
KEEP_TO = [CatalogOption(u"Left end", key="left"), CatalogOption(u"Middle", key="center"),
           CatalogOption(u"Right end", key="right")]


def _by_key(options, key):
    for o in options:
        if getattr(o, "key", None) == key:
            return o
    return options[0] if options else None


class CoolerAppViewModel(WalkinCoolerViewModel):
    """WalkinCoolerViewModel plus the refrigeration / electrical design inputs. Any change raises PropertyChanged;
    the window recomputes the load, equipment, electrical and checks from it."""

    _CHOICES = ("BoxType", "Product", "Usage", "Refrigerant", "Voltage", "FrontExposure", "BackExposure",
                "SideExposure", "CeilingExposure", "FloorExposure", "DrainDrop", "FrontMode", "KeepTo",
                "Shape", "Turn", "DoorsFace", "EntryEnd", "PanelFinish", "AccessDoor")
    _SHAPE = ("Shape", "Turn", "DoorsFace", "EntryEnd", "DoorCount2", "ClearDepth2Ft", "Wing1LengthFt", "Wing2LengthFt",
              "DoorShiftFt", "DoorShift2Ft")
    _SWITCHES = ("AddBackShelving", "AddDoorShelving", "AddLights", "AddDoorLights", "AddDoorOutlets", "CreateCircuit",
                 "CreateDoorLightCircuit")
    _FLAGS = ("AddEquipment", "AddLines", "AddClearances", "FitRoom", "UseMinimums", "BeerCave", "Smallest",
              "FixWall", "FixEntry")        # the room wall / the entry door's end as the user set it, else the tool's choice
    _ANCHORS = ("EntryAt", "DrainAt")    # {"from": "auto" | an end, "along": in, "back": in} (odishared.ui.form.anchor)
    _TEXTS = ("ExteriorDesignF", "RoofAmbientF", "LightHours", "SafetyPct", "MaxEvaporators", "RoofElevationFt",
              "WallGapIn", "FrontClearIn", "EntryClearIn", "DoorCount2", "ClearDepth2Ft", "Wing1LengthFt",
              "Wing2LengthFt", "DoorShiftFt", "DoorShift2Ft", "StorageArea")

    def __init__(self, *args, **kw):
        super(CoolerAppViewModel, self).__init__(*args, **kw)
        box, prod, usage, refr, volt, exp = _engine_options()
        self._opts = {"BoxType": box, "Product": prod, "Usage": usage, "Refrigerant": refr, "Voltage": volt,
                      "FrontExposure": exp, "BackExposure": exp, "SideExposure": exp, "CeilingExposure": exp,
                      "FloorExposure": exp, "DrainDrop": DRAIN_DROPS, "FrontMode": FRONT_MODES, "KeepTo": KEEP_TO,
                      "Shape": SHAPES, "Turn": TURNS, "DoorsFace": DOORS_FACE, "EntryEnd": ENTRY_ENDS,
                      "PanelFinish": PANEL_FINISHES, "AccessDoor": ACCESS_DOORS}
        self._sel = {"BoxType": _by_key(box, "cooler"), "Product": _by_key(prod, "general"),
                     "Usage": _by_key(usage, "typical"), "Refrigerant": _by_key(refr, "R-454C"),
                     "Voltage": _by_key(volt, "208-230/3"), "FrontExposure": _by_key(exp, "sales"),
                     "BackExposure": _by_key(exp, "kitchen"), "SideExposure": _by_key(exp, "kitchen"),
                     "CeilingExposure": _by_key(exp, "plenum"), "FloorExposure": _by_key(exp, "slab"),
                     "DrainDrop": DRAIN_DROPS[0], "FrontMode": FRONT_MODES[0], "KeepTo": KEEP_TO[0],
                     "Shape": SHAPES[0], "Turn": TURNS[0], "DoorsFace": DOORS_FACE[0], "EntryEnd": ENTRY_ENDS[0],
                     "PanelFinish": PANEL_FINISHES[0], "AccessDoor": ACCESS_DOORS[0]}
        self._txt = {"ExteriorDesignF": "95", "RoofAmbientF": "105", "LightHours": "24", "SafetyPct": "10",
                     "MaxEvaporators": "2", "RoofElevationFt": "", "WallGapIn": "0", "FrontClearIn": "",
                     "EntryClearIn": "", "DoorCount2": "5", "ClearDepth2Ft": "", "Wing1LengthFt": "",
                     "Wing2LengthFt": "", "DoorShiftFt": "", "DoorShift2Ft": "", "StorageArea": ""}
        self._hold_area = False
        self.HeldAreaSqFt = None        # clear sq ft an L keeps while wing 1 changes (HoldArea)
        self.Arrangement = None         # items moved or taken out by hand in the window (arrange.py)
        self._floor_insulated = True
        self._add_equipment = self._add_lines = self._add_clearances = True
        self._room_flags = {"FitRoom": True, "UseMinimums": False, "BeerCave": False, "Smallest": False,
                            "FixWall": False, "FixEntry": False}
        self.room_ref = None            # {"room", "wall", "dir"} of the room the cooler stands in (roomread.py)
        self._anchors = dict((n, {"from": "auto", "along": None, "back": None}) for n in self._ANCHORS)
        self.ClimateText = u""          # where Outdoor design and Roof ambient came from (climate.py)

    def _get_sel(self, name):
        return self._sel[name]

    def _set_sel(self, name, value):
        if value is not None and value is not self._sel[name]:
            self._sel[name] = value
            self.OnPropertyChanged("Selected" + name)
            if name == "BoxType":
                self.OnPropertyChanged("FloorInsulated")
                self.OnPropertyChanged("FloorText")
            if name in self._SHAPE:
                self._shape_changed()

    def _set_txt(self, name, value):
        v = "" if value is None else str(value)
        if v != self._txt[name]:
            self._txt[name] = v
            self.OnPropertyChanged(name)
            if name in self._SHAPE:
                self._shape_changed()

    def _shape_changed(self):
        self.OnPropertyChanged("IsL")
        self.OnPropertyChanged("IsRect")
        self.OnPropertyChanged("AreaText")
        self._notify_summary_changed()

    @property
    def HoldArea(self):
        """An L keeps its clear floor area: wing 2's length follows wing 1's (and the door counts)."""
        return self._hold_area

    @HoldArea.setter
    def HoldArea(self, value):
        value = bool(value)
        if value == self._hold_area:
            return
        held = None
        if value:
            from walkincooler import shape as SH
            try:
                self._hold_area = False
                ws = SH.wings(self) if self.IsL else []
                held = SH.clear_area(ws) if len(ws) == 2 else None
            except SH.ShapeError:
                held = None
        self._hold_area, self.HeldAreaSqFt = value and held is not None, held
        self.OnPropertyChanged("HoldArea")
        self._shape_changed()

    @property
    def AreaText(self):
        if not self.IsL:
            return u""
        from walkincooler import shape as SH
        try:
            return SH.area_note(self, SH.wings(self), format_feet_inches)
        except SH.ShapeError:
            return u"\u2014"

    @property
    def IsL(self):
        return self._sel["Shape"].key == "L"

    @property
    def IsRect(self):
        return not self.IsL

    def get_parsed_door_count_2(self):
        try:
            n = int(self._txt["DoorCount2"].strip())
            return n if n > 0 else None
        except ValueError:
            return None

    def get_parsed_clear_depth_2_ft(self):
        """Clear depth of wing 2; None when blank (as wing 1)."""
        try:
            x = float(self._txt["ClearDepth2Ft"].strip())
            return x if x > 0.0 else None
        except ValueError:
            return None

    def _validate(self):
        msg = super(CoolerAppViewModel, self)._validate()
        if msg or not self.IsL:
            return msg
        n2, txt = self.get_parsed_door_count_2(), self._txt["ClearDepth2Ft"].strip()
        if n2 is None or n2 > 50:
            return "Enter a valid number of doors for wing 2 (1 - 50)."
        d2 = self.get_parsed_clear_depth_2_ft()
        if txt and (d2 is None or d2 < MIN_CLEAR_DEPTH_FT):
            return "Clear depth of wing 2 must be at least 7.5 ft (7'-6\"), or blank for the depth of wing 1."
        for name, what in (("Wing1LengthFt", u"Wing 1 length"), ("Wing2LengthFt", u"Wing 2 length"),
                           ("DoorShiftFt", u"Doors shift"), ("DoorShift2Ft", u"Wing 2 doors shift")):
            txt_ = self._txt[name].strip()
            try:
                if txt_:
                    float(txt_)
            except ValueError:
                return u"{0} must be a number of feet, or blank.".format(what)
        if self.AddDoorShelving and d2 and self.get_door_shelf_spec()[0] / 12.0 + 3.0 > d2:
            return "Wing 2 is too shallow for the shelving plus a 3'-0\" aisle."
        return self._plan().message

    def _plan(self):
        from walkincooler import layout as LY
        return LY.plan_from(self)

    def _l_size(self, clear):
        p = self._plan()
        return u"{0} x {1} H ({2})".format(p.size_text(format_feet_inches, clear), format_feet_inches(p.height),
                                           u"Clear" if clear else u"Exterior") if p.ok else u"\u2014"

    @property
    def DoorBankWidthDisplay(self):
        if not self.IsL:
            return super(CoolerAppViewModel, self).DoorBankWidthDisplay
        p = self._plan()
        return u" + ".join(u"{0} ({1} doors)".format(format_feet_inches(w.bank_w), w.door_n) for w in p.wings) \
            if p.ok else u"\u2014"

    @property
    def ClearInteriorDimensionsDisplay(self):
        return self._l_size(True) if self.IsL else super(CoolerAppViewModel, self).ClearInteriorDimensionsDisplay

    @property
    def ExteriorDimensionsDisplay(self):
        return self._l_size(False) if self.IsL else super(CoolerAppViewModel, self).ExteriorDimensionsDisplay

    @property
    def EstimatedLightCountDisplay(self):
        if not self.IsL:
            return super(CoolerAppViewModel, self).EstimatedLightCountDisplay
        from walkincooler import layout as LY
        p = self._plan()
        if not p.ok:
            return u"\u2014"
        c = LY.counts(self, p)
        return u"{0} ceiling  |  {1} door vertical  |  {2} box-top outlet(s)".format(
            c["box_lights"], c["door_lights"], c["box_outlets"])

    def select_key(self, name, key):
        """Select the option of choice `name` (e.g. "Refrigerant") whose key is `key`."""
        for o in self._opts[name]:
            if o.key == key:
                self._set_sel(name, o)
                return True
        return False

    @property
    def FloorInsulated(self):
        """A freezer always has insulated floor panels."""
        return self._floor_insulated or self._sel["BoxType"].key == "freezer"

    @FloorInsulated.setter
    def FloorInsulated(self, value):
        if bool(value) != self._floor_insulated:
            self._floor_insulated = bool(value)
            self.OnPropertyChanged("FloorInsulated")
            self.OnPropertyChanged("FloorText")

    @property
    def FloorText(self):
        if self._sel["BoxType"].key == "freezer":
            return u"Insulated floor panels (always, for a freezer)"
        return u"6\" red quarry tile" + (u" on insulated floor panels" if self._floor_insulated else u"")

    @property
    def AddEquipment(self):
        """Model the unit cooler(s) and the roof condensing unit (with the roof reference plane)."""
        return self._add_equipment

    @AddEquipment.setter
    def AddEquipment(self, value):
        if bool(value) != self._add_equipment:
            self._add_equipment = bool(value)
            self.OnPropertyChanged("AddEquipment")

    @property
    def AddLines(self):
        """Model the refrigerant lines and the condensate drain."""
        return self._add_lines

    @AddLines.setter
    def AddLines(self, value):
        if bool(value) != self._add_lines:
            self._add_lines = bool(value)
            self.OnPropertyChanged("AddLines")

    @property
    def AddClearances(self):
        """Place the shared clearance zones (aisle, air space behind unit coolers, condensing unit service)."""
        return self._add_clearances

    @AddClearances.setter
    def AddClearances(self, value):
        if bool(value) != self._add_clearances:
            self._add_clearances = bool(value)
            self.OnPropertyChanged("AddClearances")

    def settings(self):
        """The design inputs as plain data (for storing with a placed cooler)."""
        d = dict((n, self._sel[n].key) for n in self._CHOICES)
        d.update(self._txt)
        d["FloorInsulated"] = self._floor_insulated
        for n in self._SWITCHES:                              # as chosen, not as counted in the model
            d[n] = bool(getattr(self, n))
        d["LightLevel"] = self.SelectedLightSpacing.Label     # not read from the model: a deleted light would change it
        for n in self._FLAGS:
            d[n] = getattr(self, n)
        d["Room"] = self.room_ref
        d["DrainSink"] = getattr(self, "drain_sink", None)              # UniqueId of the floor sink the drain runs to
        d["Shared"] = dict(getattr(self, "shared", None) or {})         # {wall role: unit whose panel stands there}
        d["Serves"] = dict(getattr(self, "serves", None) or {})         # {wall role: unit that relies on this panel}
        d["Depth"] = self.ClearDepthFt
        d["Accepted"] = list(getattr(self, "accepted", None) or [])     # Check findings the user chose to leave
        for n in self._ANCHORS:
            d[n] = dict(self._anchors[n])
        d["HoldArea"], d["HeldAreaSqFt"] = self._hold_area, self.HeldAreaSqFt
        d["Arrangement"] = self.Arrangement
        return d

    def apply_settings(self, d):
        for n in self._CHOICES:
            if n in d:
                self.select_key(n, d[n])
        for n in self._TEXTS:
            if n in d:
                self._set_txt(n, d[n])
        if "FloorInsulated" in d:
            self.FloorInsulated = d["FloorInsulated"]
        for n in self._SWITCHES:
            if n in d:
                setattr(self, n, bool(d[n]))
        for o in self.LightSpacingOptions:
            if o.Label == d.get("LightLevel"):
                self.SelectedLightSpacing = o
        for n in self._FLAGS:
            if n in d:
                setattr(self, n, d[n])
        self.room_ref = d.get("Room")
        self.drain_sink = d.get("DrainSink")
        self.shared, self.serves = dict(d.get("Shared") or {}), dict(d.get("Serves") or {})
        self.accepted = list(d.get("Accepted") or [])
        for n in self._ANCHORS:
            if d.get(n):
                setattr(self, n, d[n])
        self.Arrangement = d.get("Arrangement")
        if d.get("HoldArea") and d.get("HeldAreaSqFt"):
            self._hold_area, self.HeldAreaSqFt = True, d["HeldAreaSqFt"]
            self.OnPropertyChanged("HoldArea")
            self._shape_changed()
        if len(self.shared) > 1 and d.get("Depth"):                     # no side wall left to measure it from
            self.ClearDepthFt = d["Depth"]


def _add_room_flag(name):
    def get(self):
        return self._room_flags[name]

    def set_(self, value):
        if bool(value) != self._room_flags[name]:
            self._room_flags[name] = bool(value)
            self.OnPropertyChanged(name)
    setattr(CoolerAppViewModel, name, property(get, set_))


def _add_choice(name):
    def opts(self):
        return self._opts[name]

    def get(self):
        return self._sel[name]

    def set_(self, value):
        self._set_sel(name, value)
    setattr(CoolerAppViewModel, name + "Options", property(opts))
    setattr(CoolerAppViewModel, "Selected" + name, property(get, set_))


def _add_text(name):
    def get(self):
        return self._txt[name]

    def set_(self, value):
        self._set_txt(name, value)
    setattr(CoolerAppViewModel, name, property(get, set_))


def _add_anchor(name):
    def get(self):
        return self._anchors[name]

    def set_(self, value):
        value = {"from": (value or {}).get("from") or "auto", "along": (value or {}).get("along"),
                 "back": (value or {}).get("back")}
        if value != self._anchors[name]:
            self._anchors[name] = value
            self.OnPropertyChanged(name)
    setattr(CoolerAppViewModel, name, property(get, set_))


def anchored(a):
    """The anchor's (end, along ft, back ft or None) when the user placed the item, else None."""
    if not a or a.get("from", "auto") == "auto" or a.get("along") is None:
        return None
    back = a.get("back")
    return a["from"], float(a["along"]) / 12.0, (float(back) / 12.0 if back is not None else None)


for _n in CoolerAppViewModel._ANCHORS:
    _add_anchor(_n)
for _n in ("FitRoom", "Smallest", "UseMinimums", "BeerCave", "FixWall", "FixEntry"):
    _add_room_flag(_n)
for _n in CoolerAppViewModel._CHOICES:
    _add_choice(_n)
for _n in CoolerAppViewModel._TEXTS:
    _add_text(_n)
