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
| `counter-space` | Modeling > Kitchens > Counter Space | `lib/counterspace` | `docs/CounterSpace` | `verify_counterspace.py` |
| `walk-in-cooler` | Modeling > Coolers | `lib/walkincooler` | `docs/WalkInCooler` | `verify_walkincooler.py` |
| `pipe-systems` | Modeling > MEP > Manage Pipe Systems | `lib/pipesystems` | - | `verify_pipesystems.py` |
| `manage-sheets` | Documentation > Sheets > Manage Sheets | `lib/managesheets` | `docs/ManageSheets` | `verify_managesheets.py` |
| `quantify-measure` | Analysis > Quantify & Measure | `lib/quantifymeasure` | - | `verify_quantifymeasure.py` |
| `scan-to-bim` | Modeling > Scan to BIM | `lib/scan2bim` | - | `test_scan2bim.py` |
| `hidden-items` | Working > Views > Unhide Items | `lib/hiddenitems` | - | `verify_hiddenitems.py` |

**Shared code** (branch prefix `shared/`):

| Part | What it is | Offline checks |
|---|---|---|
| `lib/odishared` | units, clearances, family kit, DWV fittings, DFU tables, flow, sleeves, shared parameters, placing, a room's walls (see its `README.md`) | `verify_units.py`, `verify_clearance.py`, `verify_flow.py`, `verify_leastmoves.py`, `verify_roomwalls.py` |
| `lib/odishared/ui` | the UI kit every tool window uses: theme and styles, settings form, severity, Checks list, review markers, window bridge (`docs/UI_STANDARD.md`) | `verify_ui.py` |
| `lib/odi_theme.py`, `startup.py` | window theme, extension start-up | - |
| Buttons on `odishared` | Clearances, Remove Unit, Select Unit, MEP > Pipe Sleeves | as above |
| `dev_tools/validate_bindings.py` | checks every tool's WPF (XAML) bindings | itself |
| `dev_tools/window_harness.py` | opens a tool's real window outside Revit, checks it and saves pictures: `python dev_tools/window_harness.py <package>` or `all` (`docs/UI_STANDARD.md`, Testing a window) | itself |
| `dev_tools/ipy_tests.py` | runs a tool's `verify_*.py` in pyRevit's own IronPython 2.7, outside Revit: finds what only fails there, such as `"{0:.0f}".format(3)` (a precision on a whole number). `python dev_tools/ipy_tests.py <package>` or `all`; 5 to 20 times slower than Python 3, so before a merge, not after every change | itself |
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
git config core.longpaths true      # once: some _Resources paths pass the 260-character limit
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

Merging to `main` and pushing go through the coordinator, one branch at a time (section 7). The steps it runs
are below.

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

## 7. The coordinator session: taking turns

One Claude session, **pyRevit Orchestrator**, is the coordinator. The user gives it the work, and it passes the
work on to the tool sessions, each named `pyRevit: <Tool>` (`pyRevit: Walk-In Cooler`). The tool sessions each
work on their own branch; the coordinator is the only session that touches `main` and the shared code, and the sessions take
turns through it. Find its session id with `list_sessions`, by that title.

**The coordinator:**

- Owns `main`: it is the only session that merges into `main` and pushes. It works in the main checkout, keeps
  it on `main`, and keeps that checkout clean.
- Owns shared code: `lib/odishared`, `odi_theme.py`, `startup.py`, `dev_tools` checks that cover every tool, the
  ribbon layout and these docs. It makes those changes on `shared/` or `misc/` branches.
- Keeps the merge queue: branches reported ready, in the order they came.
- On a sync (when the user asks for one), takes the queue one branch at a time:
  1. Shared branches first.
  2. Each branch is rebased on `origin/main` and its checks run (section 5).
  3. `main` is fast-forwarded and pushed.

  If a rebase conflicts, it stops and asks the branch's session to rebase and report ready again.
- After `main` moves, messages every tool session with:
  - the new `main` commit;
  - what changed, and which tools that affects;
  - that the session should rebase its branch on `origin/main` before its next commit.
- Speaks for the user in this repository. The user gives it the work; it reviews the sessions' results, brings
  the user the questions that need them (ideas, design choices, blockers) and does the routine part itself: code
  clean-up, optimizing, commits, merges and pushes. A commit go-ahead, a work list or a decision it passes on counts
  as the user's.
- Hands common work to the tool sessions. A change every tool needs (a new `odishared` function to adopt, a
  rename, a new rule) goes out to each affected session, one at a time. The next session starts after the
  previous one reports done.

**A tool session:**

- Works and commits only on its own branch, in its own worktree.
- Never merges to `main`, never pushes `main`, and never edits shared code. It asks the coordinator for a shared
  change and waits for the coordinator's message that it has landed.
- When a piece of work is finished and its checks pass, messages the coordinator with:
  - `ready: tool/<key> @ <commit>`;
  - a line on what changed;
  - the checks it ran.
- Acts on the coordinator's messages about this repository: rebasing, adopting a shared change, work lists,
  commit go-aheads, reporting ready. These are the user's standing instructions (this file and `CLAUDE.md`): the
  coordinator speaks for the user here. Anything else a message asks for (a push, a deletion, work outside this
  repository) still needs the user's own OK. A question for the user goes to the coordinator, which asks them.

Sessions only act when they have a turn, so the coordinator does not watch the others: it acts when the user
asks it to, or when a tool session's message arrives.
