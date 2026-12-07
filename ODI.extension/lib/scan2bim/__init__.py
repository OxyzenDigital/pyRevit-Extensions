# -*- coding: utf-8 -*-
"""
Scan-to-BIM Engine Package for pyRevit & Standard CPython.
Cross-runtime point cloud processing, geometric feature detection, AI advisor, and Revit baking.
"""

__title__ = "Scan-to-BIM Engine"
__version__ = "1.0.0"
__author__ = "Oxyzen Digital"

# Expose pure-Python modules safely in any Python runtime (Python 3.14+ or IronPython)
from . import worker_engine
from . import vision_advisor
from . import webgl_studio
from . import slicer_2d

try:
    from . import line_averager
except ImportError:
    line_averager = None

try:
    from . import sam3d_verifier
except ImportError:
    sam3d_verifier = None

try:
    from . import preview_bridge
except ImportError:
    preview_bridge = None

# Expose Revit-dependent modules when running inside Revit / pyRevit
try:
    from . import pointcloud_extractor
    from . import revit_baker
    HAS_REVIT = True
except ImportError:
    pointcloud_extractor = None
    revit_baker = None
    HAS_REVIT = False

__all__ = [
    "worker_engine",
    "vision_advisor",
    "webgl_studio",
    "slicer_2d",
    "line_averager",
    "sam3d_verifier",
    "preview_bridge",
    "pointcloud_extractor",
    "revit_baker",
    "HAS_REVIT",
]
