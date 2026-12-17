# -*- coding: utf-8 -*-
"""odishared.jsontext: any name is stored and read back, in Python 3 and in IronPython (dev_tools/ipy_tests.py jsontext);
and no tool goes back to IronPython's own json.dumps."""
import io
import os
import re
import shutil
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXT = os.path.join(ROOT, "ODI.extension")
sys.path.insert(0, os.path.join(EXT, "lib"))
from odishared import jsontext as J
bad = 0


def ok(name, good):
    global bad
    bad += not good
    print("{0}  {1}".format("ok  " if good else "FAIL", name))


for name, t in (("half sign", u'1½" pipe'), ("degree", u"35 °F"), ("accent", u"Café"), ("dash and half", u"a — ½"),
                ("beyond 16 bits", u"\U0001F600"), ("control and quotes", u'a\n\t"\\\\u00bd'), ("plain", u"abc"), ("empty", u"")):
    for k in ({}, {"indent": 1}, {"sort_keys": True}, {"separators": (",", ":")}, {"ensure_ascii": False}):
        v = {"a": [t, 1, 2.5, None, True], "b" + t: {"c": t}}
        s = J.dumps(v, **k)
        ok("{0} {1}".format(name, sorted(k)), J.loads(s) == v and all(ord(c) < 128 for c in s))
tmp = tempfile.mkdtemp()
try:
    p = os.path.join(tmp, "a.json")
    with open(p, "w") as f:                                    # no encoding, as many tools do
        J.dump({"a": u"½ °"}, f, indent=2)
    with open(p) as f:
        ok("a file without an encoding", J.load(f) == {"a": u"½ °"})
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# scan2bim runs outside Revit too, without this package
for d, subs, names in os.walk(EXT):
    subs[:] = [x for x in subs if not x.startswith(".")]          # local backups, not part of the tools
    for n in names:
        p = os.path.join(d, n)
        if n.endswith(".py") and n != "jsontext.py" and os.sep + "scan2bim" not in p:
            with io.open(p, encoding="utf-8") as f:
                src = f.read()
            if re.search(r"\bjson\.dumps?\(", src):
                calls = [x for x in src.split("\n") if re.search(r"\bjson\.dumps?\(", x) and "ensure_ascii=False" not in x]
                own = re.search(r"^\s*import json\b|^\s*import .*, *json\b", src, re.M)
                ok("{0} stores any name".format(os.path.relpath(p, EXT)), not (calls and own))
print("{0} failure(s)".format(bad))
sys.exit(1 if bad else 0)
