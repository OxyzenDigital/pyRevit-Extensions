# -*- coding: utf-8 -*-
"""Design ambient from the project's location: the nearest city in climate.json (plain data; CPython can read it).

The window fills Outdoor design and Roof ambient from it for a new cooler; both stay editable."""
import io
import json
import math
import os

PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "climate.json")


class Climate(object):
    def __init__(self, data):
        self.cities = list(data.get("cities") or [])
        self.roof_add_f = float(data.get("roof_add_f", 10))
        self.far_mi = float(data.get("far_mi", 150))


def load(path=None):
    with io.open(path or PATH, encoding="utf-8") as f:
        return Climate(json.load(f))


def miles(lat1, lon1, lat2, lon2):
    """Great-circle distance in miles between two points in degrees."""
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = p2 - p1, math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 3958.8 * 2 * math.asin(min(1.0, math.sqrt(a)))


def nearest(lat, lon, climate=None):
    """(city, miles) of the nearest city in the table, or (None, None)."""
    c = climate or load()
    best = None
    for city in c.cities:
        d = miles(lat, lon, city["lat"], city["lon"])
        if best is None or d < best[1]:
            best = (city, d)
    return best or (None, None)


def for_site(lat, lon, climate=None):
    """(outdoor design F, roof ambient F, note) for a site in degrees, or None when the table is empty."""
    c = climate or load()
    city, d = nearest(lat, lon, c)
    if city is None:
        return None
    note = u"From {0}, {1} ({2:.0f} mi from the project site): typical, check the local design data".format(
        city["name"], city["state"], d)
    if d > c.far_mi:
        note += u". The nearest city in the table is far away: enter the site's own values"
    return float(city["design_f"]), float(city["design_f"]) + c.roof_add_f, note


def site_of(doc):
    """(lat, lon) in degrees of the document's site location, or None."""
    try:
        s = doc.SiteLocation
        return math.degrees(s.Latitude), math.degrees(s.Longitude)
    except Exception:
        return None
