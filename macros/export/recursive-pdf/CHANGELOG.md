# Changelog

## 0.2.1-beta (2026-12-18)

- Preflight checks every already-open drawing in the export queue, including views on inactive sheets.
- Stop before the export loop when any open drawing needs irreversible quality conversion or cannot be verified. List the drawings to close and log full paths and reasons.
- Preserve the existing noninteractive export loop, safe cancellation, per-output failure logging and final summary.
- SOLIDWORKS compilation and runtime testing pending.

## 0.2.0-beta (2026-12-18)

- Fix the 0.1.1-beta all-sheet PDF failure by using the documented SaveAs all-sheet default, without SetSheets.
- Export DXF from each drawing sheet alongside its PDF, with dated names and indexed multi-sheet DXF filenames.
- Remove the weld-symbol checkbox; inspect native drawing weld symbols automatically.
- Verify/convert draft drawing views to High Quality before publishing. Preserve the effective display mode and protect already-open drawings that require irreversible conversion.
- Save and restore the temporary DXF preferences. Stage, validate and log each output independently.
- Keep the production STEP macro unchanged. SOLIDWORKS compilation and runtime testing pending.

## 0.1.1-beta (2026-12-18)

- Move the optional weld-symbol checkbox into the destination picker using the STEP macro's dialog layout and compatibility fallback.
- Keep the checkbox off by default and log fallback diagnostics. SOLIDWORKS runtime testing is pending.

## 0.1.0-beta (2026-12-18)

- Initial standalone recursive drawing-to-PDF macro.
- Export all sheets of adjacent same-named drawings for the active assembly and its unique unsuppressed external components.
- Use the existing STEP exporter folder structure and weldment classification rules, with optional native drawing weld-symbol inspection.
- Append the local date, preserve existing exports on collisions, stage and check PDFs, report missing drawings and failures, and support safe-boundary cancellation.
- Static review complete; SOLIDWORKS compile and runtime tests pending.
