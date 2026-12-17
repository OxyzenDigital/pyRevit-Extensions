# -*- coding: utf-8 -*-
"""Runs the offline tests in the IronPython 2.7 engine that comes with pyRevit, outside Revit. (CPython 3, Windows.)

    python dev_tools/ipy_tests.py walkincooler
    python dev_tools/ipy_tests.py all --root <another worktree>

The tools run in IronPython, the tests normally in Python 3, and the two differ: "{0:.0f}".format(3) is an error in
IronPython (a precision on a whole number), sum([]) is a whole number, sorting and dividing differ. What fails only here
fails for the user. Each test runs in a process of its own; nothing touches a running Revit.

Exit code: 0 all pass, 1 one failed, 2 the engine was not found."""

import argparse
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time

from window_harness import PARTS, ROOT, find_engine


def run(engine, root, script, timeout):
    """(passed, its output)"""
    tmp = tempfile.mkdtemp(prefix="odi_tests_")
    env = dict(os.environ, APPDATA=tmp, LOCALAPPDATA=tmp, USERPROFILE=tmp, HOME=tmp)      # settings go here, not to the user's
    job = os.path.join(tmp, "job.json")
    with open(job, "w", encoding="utf-8") as f:
        json.dump({"script": script}, f)
    ps = os.path.join(os.environ.get("SYSTEMROOT", r"C:\Windows"), "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
    try:
        p = subprocess.run([ps, "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-File", os.path.join(PARTS, "host.ps1"),
                            "-Engine", engine, "-Parts", PARTS, "-Lib", os.path.join(root, "ODI.extension", "lib"), "-Job", job,
                            "-Tmp", tmp, "-Driver", "tests.py"], env=env, cwd=tmp, stdout=subprocess.PIPE,
                           stderr=subprocess.STDOUT, timeout=timeout)
        text = p.stdout.decode("utf-8", "replace")
    except subprocess.TimeoutExpired as ex:
        text = (ex.stdout or b"").decode("utf-8", "replace") + "\nFAIL  stopped after {0} s".format(timeout)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return bool(re.search(r"^EXIT 0\s*$", text, re.M)), text


def main():
    ap = argparse.ArgumentParser(description="Run the offline tests in pyRevit's IronPython 2.7.")
    ap.add_argument("package", help="verify_<package>.py, or all")
    ap.add_argument("--root", default=ROOT, help="another checkout or worktree to test")
    ap.add_argument("--engine", help="folder of pyRevit's IronPython 2.7 engine (bin/netfx/engines/IPY27...)")
    ap.add_argument("--timeout", type=int, default=1800, help="seconds one test may take")
    a = ap.parse_args()
    engine, tried = find_engine(a.engine)
    if engine is None:
        print("pyRevit's IronPython 2.7 engine was not found in:\n  " + "\n  ".join(tried))
        return 2
    root = os.path.abspath(a.root)
    scripts = sorted(glob.glob(os.path.join(root, "dev_tools", "verify_{0}.py".format("*" if a.package == "all" else a.package))))
    if not scripts:
        ap.error("no dev_tools/verify_{0}.py in {1}".format(a.package, root))
    bad = []
    for s in scripts:
        t = time.time()
        ok, text = run(engine, root, s, a.timeout)
        name = os.path.basename(s)
        print("{0}  {1}  {2:.0f} s".format("ok  " if ok else "FAIL", name, time.time() - t), flush=True)
        if not ok:
            bad.append(name)
            lines = text.rstrip().split("\n")
            at = [i for i, x in enumerate(lines) if re.match(r"FAIL|Traceback", x)]
            shown = -1
            for i in at[:8]:
                if i < shown:
                    continue
                shown = i + 12
                print("\n".join("      " + x.rstrip()[:200] for x in lines[i:i + 12]))
            if not at:
                print("\n".join("      " + x.rstrip()[:200] for x in lines[-15:]))
    print("\nipy_tests: " + ("failed: " + ", ".join(bad) if bad else "all pass"))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
