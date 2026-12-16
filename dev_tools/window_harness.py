# -*- coding: utf-8 -*-
"""Opens a tool's real window outside Revit, checks it and takes pictures. (CPython 3, Windows.)

    python dev_tools/window_harness.py commkitchen
    python dev_tools/window_harness.py commkitchen KitchenApp --themes light --sizes 1380x860
    python dev_tools/window_harness.py all

The tool's own code runs, in the IronPython 2.7 engine that comes with pyRevit, in a PowerShell process of its own:
nothing here touches a running Revit. The Revit API and pyrevit are stand-ins (window_harness/standins.py) that behave
as an empty model with nothing selected. For each theme it opens the window as the ribbon button does (package.app
.launch), waits until Create is laid out from its defaults, opens Check, and saves a PNG of each tab at each size in
dev_tools/out/windows/.

It fails on: an error while opening, an error on the window's thread or a background thread, a traceback shown in the
window, a window that never settles, or a case's own checks. A tool can add a case, dev_tools/window_harness/cases/
<package>.py: create(win, h) to work the window, check(win, h) to fill Check with a sample.

What it cannot show: anything that reads or changes a real model (Pick, Place, Update, reading a room).

The engine: --engine, else the ODI_IPY_ENGINE environment variable, else the pyRevit clones in pyRevit_config.ini, else
the usual pyRevit folders. Exit code: 0 passed, 1 failed, 2 the engine was not found."""

import argparse
import configparser
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PARTS = os.path.join(HERE, "window_harness")
OUT = os.path.join(HERE, "out", "windows")
DLL = "pyRevitLabs.IronPython.dll"
TOOLS = ("commkitchen", "coffeestation", "counterspace", "walkincooler", "adarestroom")


def _clones():
    """Folders where pyRevit may be, the registered clones first."""
    appdata = os.environ.get("APPDATA", "")
    out = []
    try:
        cp = configparser.ConfigParser(interpolation=None, strict=False)
        cp.read(os.path.join(appdata, "pyRevit", "pyRevit_config.ini"), encoding="utf-8-sig")
        out += list(json.loads(cp.get("environment", "clones")).values())
    except Exception:
        pass
    for base in (appdata, os.environ.get("PROGRAMDATA", ""), os.environ.get("PROGRAMFILES", "")):
        if base:
            out += sorted(glob.glob(os.path.join(base, "pyRevit*")))
    return out


def find_engine(given=None):
    """The folder of pyRevit's IronPython 2.7 engine for .NET Framework, or None; and where it looked."""
    tried = []
    for d in [given, os.environ.get("ODI_IPY_ENGINE")]:
        if d:
            tried.append(d)
            if os.path.isfile(os.path.join(d, DLL)):
                return os.path.abspath(d), tried
            if d == given:
                return None, tried                        # asked for this one: do not quietly take another
    for c in _clones():
        pat = os.path.join(c, "bin", "netfx", "engines", "IPY27*")
        tried.append(pat)
        for d in sorted(glob.glob(pat), reverse=True):
            if os.path.isfile(os.path.join(d, DLL)):
                return d, tried
    return None, tried


def window_class(lib, package):
    """The name of the package's window class in app.py."""
    with open(os.path.join(lib, package, "app.py"), encoding="utf-8") as f:
        m = re.search(r"^class (\w+)\(forms\.WPFWindow", f.read(), re.M)
    return m.group(1) if m else ""


def run(engine, lib, package, cls, theme, sizes, out, timeout):
    """One window in one theme. Returns True when it passed."""
    tmp = tempfile.mkdtemp(prefix="odi_window_")          # the tool's settings go here, not in the user's profile
    env = dict(os.environ, APPDATA=tmp, LOCALAPPDATA=tmp, USERPROFILE=tmp, HOME=tmp)
    job = {"package": package, "cls": cls, "theme": theme, "sizes": sizes, "out": out, "parts": PARTS, "tmp": tmp,
           "timeout": timeout}
    path = os.path.join(tmp, "job.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(job, f)
    ps = os.path.join(os.environ.get("SYSTEMROOT", r"C:\Windows"), "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
    try:                                                  # cwd: PowerShell leaves a cache folder where it runs
        p = subprocess.run([ps, "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-File", os.path.join(PARTS, "host.ps1"),
                            "-Engine", engine, "-Parts", PARTS, "-Lib", lib, "-Job", path, "-Tmp", tmp],
                           env=env, cwd=tmp, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=timeout * 4 + 60)
        text, code = p.stdout.decode("utf-8", "replace"), p.returncode
    except subprocess.TimeoutExpired as ex:
        text, code = (ex.stdout or b"").decode("utf-8", "replace") + "\nFAIL  stopped: it took too long", 1
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print(text.rstrip())
    return code == 0 and "\nDONE" in "\n" + text and not re.search(r"^FAIL", text, re.M)


def main():
    ap = argparse.ArgumentParser(description="Open a tool's window outside Revit, check it and take pictures.")
    ap.add_argument("package", help="the tool's package in ODI.extension/lib, or all")
    ap.add_argument("cls", nargs="?", help="its window class (default: the one in app.py)")
    ap.add_argument("--themes", default="light,dark")
    ap.add_argument("--sizes", default="1380x860,1040x600")
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--root", default=ROOT, help="another checkout or worktree whose tool to open")
    ap.add_argument("--engine", help="folder of pyRevit's IronPython 2.7 engine (bin/netfx/engines/IPY27...)")
    ap.add_argument("--timeout", type=int, default=120, help="seconds a window may take to settle")
    a = ap.parse_args()
    engine, tried = find_engine(a.engine)
    if engine is None:
        print("pyRevit's IronPython 2.7 engine was not found, so no window was opened. Looked for {0} in:\n  {1}\n"
              "Install pyRevit, or give the folder: --engine <clone>\\bin\\netfx\\engines\\IPY2712PR (or set "
              "ODI_IPY_ENGINE).".format(DLL, "\n  ".join(tried) or "(no pyRevit folder on this computer)"))
        return 2
    lib = os.path.join(os.path.abspath(a.root), "ODI.extension", "lib")
    packages = TOOLS if a.package == "all" else (a.package,)
    for p in packages:
        if not os.path.isfile(os.path.join(lib, p, "app.py")):
            ap.error("no window in {0}: it has no app.py".format(os.path.join(lib, p)))
    os.makedirs(a.out, exist_ok=True)
    bad = []
    for p in packages:
        for theme in a.themes.split(","):
            print("== {0}, {1}".format(p, theme), flush=True)
            if not run(engine, lib, p, a.cls or window_class(lib, p), theme, a.sizes.split(","), os.path.abspath(a.out), a.timeout):
                bad.append("{0} ({1})".format(p, theme))
    print("\nwindow_harness: " + ("failed: " + ", ".join(bad) if bad else "all windows pass") + ". Pictures: " + a.out)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
