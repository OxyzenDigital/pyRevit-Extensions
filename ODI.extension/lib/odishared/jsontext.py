# -*- coding: utf-8 -*-
"""json for the tools: IronPython's own json.dumps fails as soon as a text holds a character from U+0080 to U+00FF: the
1/2 sign of a pipe type, a degree sign, the e of Cafe with its accent. Here the text is always plain ASCII (\\uXXXX), so it
can go to a file of any encoding.

    from odishared import jsontext as json        # dumps, dump, loads, load as usual
"""
from __future__ import absolute_import

import json
import re

_OTHER = re.compile(u"[^\\x00-\\x7f]")
load, loads = json.load, json.loads


def _esc(m):
    n = ord(m.group(0))
    if n > 0xFFFF:                                             # Python 3: one character, two in JSON
        n -= 0x10000
        return u"\\u{0:04x}\\u{1:04x}".format(0xD800 | (n >> 10), 0xDC00 | (n & 0x3FF))
    return u"\\u{0:04x}".format(n)


def dumps(obj, **k):
    """As json.dumps, always in ASCII: these characters only stand inside quoted texts, so escaping the result is right."""
    k["ensure_ascii"] = False
    return _OTHER.sub(_esc, json.dumps(obj, **k))


def dump(obj, f, **k):
    f.write(dumps(obj, **k))
