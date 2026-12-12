# -*- coding: utf-8 -*-
"""How many plumbing fixtures a building needs, from its occupancy and occupant load: IPC Table 2902.1 (2021), with
2902.1.1 (occupants split evenly between the sexes), 419.2 (urinals for part of the water closets) and 2902.2
(when separate facilities are needed). Pure Python.

Check the edition and amendments your jurisdiction adopted: the ratios below are the model code's, and many states
change them. Values are per sex unless the row says otherwise; a count is always rounded up, and an occupancy with
anyone in it needs at least one of each."""

import math

from adarestroom.catalog import Option


def _ratio(n, per):
    return int(math.ceil(n / float(per))) if n > 0 else 0


def _tiered(n, first, per_first, per_rest):
    """1 per per_first for the first `first` occupants, then 1 per per_rest for the rest (Group B)."""
    if n <= 0:
        return 0
    if n <= first:
        return _ratio(n, per_first)
    return _ratio(first, per_first) + _ratio(n - first, per_rest)


# Table 2902.1. wc / lav: (men, women) as "1 per N", or a function of the occupants of one sex.
# urinal_share: the part of the men's water closets urinals may stand for (IPC 419.2: 67 % assembly and educational,
# 50 % other). single_upto: the occupant load up to which one single-user room for everyone may do (IPC 2902.2,
# exceptions; 15 for every occupancy).
OCCUPANCIES = [
    Option("b", u"B - Business (offices, banks, clinics, labs)",
           wc=lambda n: _tiered(n, 50, 25, 50), lav=lambda n: _tiered(n, 80, 40, 80),
           urinal_share=0.5, single_upto=25),
    Option("m", u"M - Mercantile (stores, convenience stores)", wc=(500, 500), lav=(750, 750),
           urinal_share=0.5, single_upto=100),
    Option("a2r", u"A-2 - Restaurants, cafeterias, food courts", wc=(75, 75), lav=(200, 200),
           urinal_share=0.67, single_upto=15),
    Option("a2n", u"A-2 - Nightclubs, bars, taverns", wc=(40, 40), lav=(75, 75), urinal_share=0.67, single_upto=15),
    Option("a1", u"A-1 - Theaters, concert halls", wc=(125, 65), lav=(200, 200), urinal_share=0.67, single_upto=15),
    Option("a3", u"A-3 - Galleries, museums, gyms, libraries, lecture halls", wc=(125, 65), lav=(200, 200),
           urinal_share=0.67, single_upto=15),
    Option("a3w", u"A-3 - Places of worship", wc=(150, 75), lav=(200, 200), urinal_share=0.67, single_upto=15),
    Option("a3t", u"A-3 - Passenger terminals", wc=(500, 500), lav=(750, 750), urinal_share=0.67, single_upto=15),
    Option("e", u"E - Educational", wc=(50, 50), lav=(50, 50), urinal_share=0.67, single_upto=15),
    Option("f", u"F-1 / F-2 - Factory and industrial", wc=(100, 100), lav=(100, 100), urinal_share=0.5,
           single_upto=15),
    Option("s", u"S-1 / S-2 - Storage", wc=(100, 100), lav=(100, 100), urinal_share=0.5, single_upto=15),
]
BY_KEY = dict((o.Key, o) for o in OCCUPANCIES)
AMBULATORY_FROM = 6          # ADA 213.3.1: 6 or more WCs and urinals in a toilet room add an ambulatory stall


def _need(rule, n, sex):
    if callable(rule):
        return rule(n)
    return _ratio(n, rule[0 if sex == "men" else 1])


class Count(object):
    """The fixtures one room (men's or women's) needs."""

    def __init__(self, sex, occupants, wc, urinals, lav):
        self.sex = sex
        self.occupants = occupants
        self.wc = wc                    # water closets, after urinals took their share
        self.urinals = urinals
        self.lav = lav

    @property
    def stalls(self):
        """Accessible + ambulatory + other stalls: the water closets, each in its own compartment."""
        return self.wc

    @property
    def ambulatory(self):
        """ADA 604.8.2 / 213.3.1: an ambulatory stall as well when the room has 6 or more WCs and urinals."""
        return 1 if self.wc + self.urinals >= AMBULATORY_FROM and self.wc >= 2 else 0

    def describe(self):
        bits = [u"{0} WC".format(self.wc)]
        if self.urinals:
            bits.append(u"{0} urinal{1}".format(self.urinals, u"" if self.urinals == 1 else u"s"))
        bits.append(u"{0} lavator{1}".format(self.lav, u"y" if self.lav == 1 else u"ies"))
        return u", ".join(bits)


def count(occupancy, load, men_share=0.5, urinals=True):
    """{men: Count, women: Count, single: bool (one single-user room for everyone may do), lines: [str]} for an
    occupant load. urinals: use urinals for as many of the men's WCs as 419.2 allows (at least one WC stays)."""
    occ = BY_KEY[occupancy] if not isinstance(occupancy, Option) else occupancy
    load = max(0, int(math.ceil(load or 0)))
    men = int(math.ceil(load * men_share)) if load else 0
    women = load - men
    out = {}
    for sex, n in (("men", men), ("women", women)):
        wc = max(_need(occ.wc, n, sex), 1 if n else 0)
        lav = max(_need(occ.lav, n, sex), 1 if n else 0)
        ur = 0
        if sex == "men" and urinals and wc >= 2:
            ur = min(int(math.floor(wc * occ.urinal_share)), wc - 1)
        out[sex] = Count(sex, n, wc - ur, ur, lav)
    single = load <= occ.single_upto
    lines = [u"{0}: occupant load {1} ({2} men, {3} women; IPC 2902.1.1).".format(occ.Label.split(u" (")[0], load,
                                                                                  men, women)]
    if single:
        lines.append(u"Up to {0} occupants: one single-user restroom for everyone may do (IPC 2902.2).".format(
            occ.single_upto))
    lines.append(u"Men: {0}. Women: {1} (IPC Table 2902.1{2}).".format(
        out["men"].describe(), out["women"].describe(), u"; urinals for part of the WCs, IPC 419.2"
        if out["men"].urinals else u""))
    for sex in ("men", "women"):
        if out[sex].ambulatory:
            lines.append(u"{0}'s room: an ambulatory stall as well as the accessible one (ADA 213.3.1).".format(
                sex.capitalize() if sex == "men" else u"Women"))
    out["single"] = single
    out["lines"] = lines
    return out


def needs_multi(res):
    """True when single-user rooms cannot do: separate rooms are needed and one of them has more than one WC or
    urinal."""
    if res["single"]:
        return False
    return any(res[s].wc + res[s].urinals > 1 or res[s].lav > 1 for s in ("men", "women"))
