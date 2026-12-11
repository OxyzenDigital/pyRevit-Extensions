# ODI pyRevit extension

pyRevit tools for Revit (IronPython 2.7: no f-strings). The process is in `docs/DEVELOPMENT.md`; read it before
the first commit of a session.

## Git: one tool per branch, per worktree

- **Main checkout:** `GitHub/pyRevit-Extensions` stays on `main` (Revit loads it). Never commit tool work there
  directly, and never switch its branch.
- **Where work happens:** in a worktree under `GitHub/pyRevit-Extensions.worktrees/<key>`, on `tool/<key>`,
  `shared/<topic>` or `misc/<topic>`. The table in `docs/DEVELOPMENT.md` section 2 maps each tool to its
  folders. If the session started in the main checkout, make or open the worktree first.
- **Scope:** a tool branch touches only its own `lib/<package>`, buttons, `docs/<Tool>/` and
  `dev_tools/verify_<package>.py`. Shared code (`lib/odishared`, `odi_theme.py`, `startup.py`) changes only on a
  `shared/` branch, merged first.
- **Commits:** the subject starts with the tool's ribbon name (`Auto Dimension: ...`) or the shared part
  (`odishared.units: ...`). Commit only when the user asks (or the coordinator
  passes on that go-ahead, see below), and only this session's files.
- **Finishing:** commit on your branch, run the tool's `dev_tools/verify_*.py`, then message the coordinator
  `ready: tool/<key> @ <commit>`. Only the coordinator merges to `main` and pushes.

## Coordinator: the "pyRevit Orchestrator" session

This is the user's standing rule (`docs/DEVELOPMENT.md` section 7). The user talks to the orchestrator; it passes
the work on to the tool sessions, named `pyRevit: <Tool>`.

- **The coordinator** owns `main`, the merge queue and shared code. It merges branches one at a time when the
  user asks for a sync. It tells every tool session when `main` moves, and it hands common work to the tool
  sessions one at a time.
- **A tool session** acts on the coordinator's messages about this repository: rebasing on `origin/main`,
  adopting a shared change, reporting ready. It asks the coordinator for any shared-code change instead of
  making it. The user has made the coordinator their voice for this repository: a commit go-ahead, a work list or a
  decision it passes on counts as the user's. Anything else (a push, a deletion, work outside this repository) still
  needs the user's own OK.
- **Finding the coordinator:** `list_sessions`, by its title.

## Tool windows

Every tool window follows `docs/UI_STANDARD.md` and is built with `lib/odishared/ui` (theme, form, checks,
review markers, window bridge): the same layout, words and way of working in every tool.

## Revit testing

- Tests that change a model run in a new blank project, closed without saving. Roll back any open transaction
  first.
- On the user's own project, runs only read.
