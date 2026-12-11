# Developing the ODI pyRevit tools

How tool work is kept apart in git: one repository, one branch and one working folder (git worktree) per
tool, and the shared code on branches of its own.

## 1. Why one repository, not one per tool

pyRevit loads one extension folder (`ODI.extension`), and most tools import the shared library
(`lib/odishared`). Separate repositories would need submodules or copies of `odishared` in each, and the ribbon
would be split across several extensions. So the tools stay in this repository, and each tool's work stays apart
by **branch**, **folder** and **commit prefix**:

- **Branch:** every tool has its own; `main` only gets finished work.
- **Folder:** each branch is checked out in its own worktree, so two sessions never share one checkout.
- **Commit prefix:** every commit names the tool it touches (section 4).

The main checkout (`GitHub/pyRevit-Extensions`) always stays on `main`. It is the folder Revit loads, so the
ribbon always runs finished work.

## 2. Tools and where they live

| Tool (branch key) | Buttons | Code | Docs | Offline checks (`dev_tools/`) |
|---|---|---|---|---|
| `auto-dimension` | Documentation > Dimensions (Auto Dimension, Manage Annotations) | `lib/autodim` | `docs/AutoDimension` | `verify_autodim.py` |
| `ada-restroom` | Modeling > Restrooms | `lib/adarestroom` | - | `verify_adarestroom.py`, `restroom_gallery.py` |
| `commercial-kitchen` | Modeling > Kitchens (Commercial Kitchen, Kitchen Check, Prepare Family) | `lib/commkitchen` | - | `verify_commkitchen.py` |
| `coffee-station` | Modeling > Kitchens > Coffee Station | `lib/coffeestation` | `docs/CoffeeStation` | `verify_coffeestation.py` |
| `walk-in-cooler` | Modeling > Coolers | `lib/walkincooler` | `docs/WalkInCooler` | `verify_walkincooler.py` |
| `pipe-systems` | Modeling > MEP > Manage Pipe Systems | `lib/pipesystems` | - | `verify_pipesystems.py` |
| `manage-sheets` | Documentation > Sheets > Manage Sheets | `lib/managesheets` | `docs/ManageSheets` | `verify_managesheets.py` |
| `quantify-measure` | Analysis > Quantify & Measure | `lib/quantifymeasure` | - | `verify_quantifymeasure.py` |
| `scan-to-bim` | Modeling > Scan to BIM | `lib/scan2bim` | - | `test_scan2bim.py` |
| `hidden-items` | Working > Views > Unhide Items | `lib/hiddenitems` | - | `verify_hiddenitems.py` |

**Shared code** (branch prefix `shared/`):

| Part | What it is | Offline checks |
|---|---|---|
| `lib/odishared` | units, clearances, family kit, DWV fittings, DFU tables, flow, sleeves, shared parameters (see its `README.md`) | `verify_units.py`, `verify_clearance.py`, `verify_flow.py` |
| `lib/odi_theme.py`, `startup.py` | window theme, extension start-up | - |
| Buttons on `odishared` | Clearances, Remove Unit, Select Unit, MEP > Pipe Sleeves | as above |
| `dev_tools/validate_bindings.py` | checks every tool's WPF (XAML) bindings | itself |
| `dev_tools/filter.py` | repo housekeeping (untracks `.pyc` files) | - |

**Small scripts** (one `script.py`, no library: Site, Structural, Energy, Create Schedules, Import, Manage,
Views, Admin, Add Fittings / Align Pipes / Join Elements, Count Cooler Door) use the branch prefix `misc/`.

A new tool gets a row here in the same branch that creates it, plus `lib/<package>`, `docs/<ToolName>/` and
`dev_tools/verify_<package>.py`.

## 3. Branches and worktrees

| Prefix | Use | Example |
|---|---|---|
| `tool/<key>` | work on one tool | `tool/auto-dimension` |
| `shared/<topic>` | a change to shared code | `shared/units-imperial` |
| `misc/<topic>` | a small script, the ribbon layout, repo housekeeping | `misc/site-grading` |

Start the work in its own worktree, next to the main checkout:

```powershell
cd "C:\Users\radhi\OneDrive\03_PROFESSIONAL\OXYZEN Digital\Digital\GitHub\pyRevit-Extensions"
git fetch origin
git worktree add ..\pyRevit-Extensions.worktrees\auto-dimension -b tool/auto-dimension origin/main
```

A branch that already exists: `git worktree add ..\pyRevit-Extensions.worktrees\auto-dimension tool/auto-dimension`.

In the Claude desktop app, start each tool's session with a worktree (or in the worktree folder above): one
session per tool, never two sessions writing in the main checkout.

A tool branch does not change shared code. When a tool needs a change in `odishared`, make it on a
`shared/<topic>` branch, merge that first (section 5), then rebase the tool branch on `main`.

## 4. Commits

- One tool per commit. The subject starts with the tool's name as it appears on the ribbon, or the shared
  part's name:
  `Auto Dimension: dimension elements in linked models`, `Walk-In Cooler: ...`, `odishared.dfu: ...`,
  `Ribbon: ...`.
- The body says what changed for the user and why, and how it was checked.
- Families (`ODI*.rfa`) the tool builds go in the same commit as the code that builds them. Manufacturer
  families and `.rvt` files are never committed (`.gitignore`).
- Nothing personal or generated: `dev_tools/out/`, `config.json`, `.claude/` stay out.

## 5. Finishing: merge to main and sync

From the tool's worktree:

```powershell
git fetch origin
git rebase origin/main
python dev_tools\verify_<package>.py
```

Then also run the shared checks if `odishared` changed. From the main checkout:

```powershell
git pull --ff-only
git merge --ff-only tool/auto-dimension
git push origin main
git worktree remove ..\pyRevit-Extensions.worktrees\auto-dimension
git branch -d tool/auto-dimension
```

Merges are fast-forward only. If `--ff-only` refuses, rebase the branch again. A branch that lives on (a tool
in active development) can be pushed for backup: `git push -u origin tool/auto-dimension`.

## 6. Testing a branch in Revit

The ribbon runs the main checkout. To try a branch before merging, run its code from the worktree: a pyRevit MCP
or RevitPythonShell script puts the worktree's `ODI.extension\lib` first on `sys.path` and drops the tool's
cached modules first:

```python
import sys
LIB = r"...\pyRevit-Extensions.worktrees\auto-dimension\ODI.extension\lib"
sys.path.insert(0, LIB)
for m in list(sys.modules):
    if m.startswith("autodim"):
        del sys.modules[m]
```

Tests that change a model run in a new blank project (`app.NewProjectDocument`), closed without saving. A run on
a real project only reads it.
