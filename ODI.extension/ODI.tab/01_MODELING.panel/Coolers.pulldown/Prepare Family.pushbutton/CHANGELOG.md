# Prepare Family (Coolers) — Changelog

## Unreleased

### Added
- **Prepare Family** for walk-in coolers: use a vendor unit cooler or condensing unit in place of the ODI one. Select it
  and say which it is. The family keeps everything it has, including its types, nested parts and connectors. It gets
  **ODI Family Item**, so the tool knows what it is without going by its name. It also gets **ODI Width / Depth /
  Height** for each size a parameter changes one for one, and becomes work-plane based so it can hang from the ceiling
  or stand on the roof reference. It is saved to `_Resources/Standards`.
- From then on the cooler tool makes the catalog model's type in your family: its name, capacity and power, and its
  size when the family has the ODI controls. A family without them keeps its own size.
- A unit cooler drawn standing on its origin (most vendor families) is lowered on the ceiling face so it hangs below
  the ceiling, like the ODI one.
- Same process as the kitchen Prepare Family; the shared part is `odishared/prepfamily.py`.
