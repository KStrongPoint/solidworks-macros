# Changelog

## 0.1.0-beta (2026-12-18)

- Initial standalone recursive drawing-to-PDF macro.
- Export all sheets of adjacent same-named drawings for the active assembly and its unique unsuppressed external components.
- Use the existing STEP exporter folder structure and weldment classification rules, with optional native drawing weld-symbol inspection.
- Append the local date, preserve existing exports on collisions, stage and check PDFs, report missing drawings and failures, and support safe-boundary cancellation.
- Static review complete; SOLIDWORKS compile and runtime tests pending.
