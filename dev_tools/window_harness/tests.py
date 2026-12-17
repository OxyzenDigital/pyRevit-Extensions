# -*- coding: utf-8 -*-
"""Runs one verify_*.py in IronPython 2.7 as if from the command line. Started by ipy_tests.py through host.ps1.
What is Python 3 only and used by the tests, not the tools, is given here: open(path, encoding=...), import builtins,
types.SimpleNamespace, ast.Module(body, type_ignores)."""

import __builtin__
import ast
import io
import json
import os
import sys
import traceback
import types

with io.open(JOB, encoding="utf-8") as f:            # noqa: F821  (set by host.ps1)
    path = json.load(f)["script"]
_open = __builtin__.open


def open_(name, mode="r", *a, **k):
    return io.open(name, mode, *a, **k) if k else _open(name, mode, *a)


__builtin__.open = open_
_module = ast.Module
ast.Module = lambda body, type_ignores=None: _module(body)


class SimpleNamespace(object):
    def __init__(self, **k):
        self.__dict__.update(k)


types.SimpleNamespace = SimpleNamespace
sys.modules["builtins"] = __builtin__
sys.argv = [path]
sys.path.insert(0, os.path.dirname(path))
code = 0
try:
    execfile(path, {"__name__": "__main__", "__file__": path, "__builtins__": __builtin__})
except SystemExit as ex:
    code = ex.code
except Exception:
    print("FAIL  stopped by an error\n" + traceback.format_exc())
    code = 1
print("EXIT {0}".format(1 if code else 0))
