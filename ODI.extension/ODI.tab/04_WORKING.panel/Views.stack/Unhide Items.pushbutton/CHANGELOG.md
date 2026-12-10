# Changelog

## [v1.1.0] - 2026-12-07
### Changed
- Scanning a view takes about a third of the time.
- Long lists: select all, search, expand all and unhide no longer stall.
- Find in view, Reveal hidden and unhiding elements no longer rescan the whole model.
- No scans while the window is minimized; the list updates when it is restored.
### Fixed
- The status says when curtain panels or mullions stay hidden because their wall is hidden.

## [v1.0.0] - 2026-12-06
### Added
- Lists everything hidden in the active view: elements (by category and type), categories and subcategories, view filters, worksets.
- Search, select all, deselect all, expand all, collapse all; all of them act on the rows listed now.
- Find in view: reveals, selects and zooms to a hidden element without unhiding it.
- Notes on rows that stay invisible for another reason (category off, workset hidden) or are controlled by the view template.
