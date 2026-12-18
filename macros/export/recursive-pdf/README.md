# Recursive PDF and DXF Export

Test release 0.2.2-beta (2026-12-18). SOLIDWORKS VBA7 (64-bit).

## Run

1. Open a saved assembly in normal editing mode. Import `Recursive_PDF_Export.bas` into a separate VBA macro project with the SOLIDWORKS and SOLIDWORKS Constant type libraries referenced.
2. Run `main`. Select the same export root folder as Recursive STEP Export and click **Select Folder and Run Export**. The weld-symbol check is automatic. A standard folder picker is used if the modern picker is unavailable.
3. Preflight checks all already-open drawings in the export queue. If any require closure, the macro stops before exporting or creating category folders and lists the drawings to close. Close them manually and rerun. Full paths and reasons are in the log.
4. Review the completion summary and PDF and DXF Export Log. Press Esc while SOLIDWORKS is foregrounded to stop at a safe boundary.

## Scope and quality

- Exports the drawing of the active top-level assembly and each unique external part and assembly in the active, unsuppressed tree. The drawing must have the same basename as the model and reside beside it. Missing drawings are logged. External promoted assemblies and Toolbox models are eligible if they have drawings; virtual assembly children are traversed.
- Scans native weld symbols on every associated drawing. Parts remain Parts. Assemblies are classified as weldments when model properties qualify or native drawing weld symbols are found.
- Every sheet is inspected for draft-quality views. Draft views are converted to High Quality, preserving their effective display mode and shaded-edge setting where applicable. If quality cannot be verified, that drawing fails before export.
- Drawings opened by the macro are opened silently/read-only and closed without saving. Already-open drawings that have only High Quality views can be exported, and their original sheet is restored. Already-open drawings needing conversion or whose view quality cannot be verified block the run during preflight. No files are exported until they are closed and the macro is rerun. A drawing newly opened by the user after preflight that needs conversion is logged as a failure and skipped without a prompt. SOLIDWORKS does not support reversing a precision conversion, so this protects in-memory user edits. No native SOLIDWORKS files are saved.
- PDF export uses the documented all-sheet default of SaveAs with no ExportData object. Quality checks use GetViews across all sheets without activation. DXF switches sheets only when needed and confirms the current sheet name before saving. A mismatch skips that DXF and logs the error. The same check restores the original sheet of a previously open drawing. The macro temporarily sets the DXF active-sheet and mapping-dialog settings, then restores them. Other DXF export preferences (including mapping, scale, units, and version) are inherited from SOLIDWORKS. These DXFs are drawing-sheet exports, not sheet-metal flat patterns.

## Compatible output

| Folder | Drawing type |
| --- | --- |
| Parts | Part drawings, including weldments modeled as parts |
| Assemblies | Ordinary assembly drawings |
| Weldments | Assembly drawings with qualifying weldment properties or native weld symbols |

File-level and loaded active configuration properties follow Recursive STEP Export v1.0.0: `IsAssyWeld=1` or whole-word `Weldment` in a property whose name contains `Description`. Enable drawing weld-symbol checking in the separate STEP exporter if its classifications must match the PDF/DXF exporter.

Example (single-sheet): `Parts/PHND-081407 - 20261218.PDF` and `Parts/PHND-081407 - 20261218.DXF`.

Multi-sheet example: one `PHND-081407 - 20261218.PDF`, with `PHND-081407 - Sheet 01 - 20261218.DXF`, `PHND-081407 - Sheet 02 - 20261218.DXF`, etc. The log maps each DXF to the actual sheet name. Date is captured once at run start. Existing outputs are preserved with numbered conflict suffixes. The STEP exporter and existing STEP files are untouched.

Each output is staged, checked for basic format markers and moved to the destination without overwriting. PDFs and DXFs are validated and published independently; a failure in one format does not prevent attempting the other. A cancellation or error can leave partial results and staged recovery files. The macro does not display interactive prompts during the export loop; it presents a preflight notice only when blocked, or a single completion summary otherwise. Silent SOLIDWORKS calls reduce native dialogs, but unexpected host dialogs remain a runtime-test item. Structural checks do not verify geometric accuracy, PDF page count, or DXF scale. Check warnings before releasing files.

## Beta test checklist

- Repeat the 0.2.1-beta test where all 59 drawings failed before saving. Check QUALITY SHEET, HIGH QUALITY, SAVE PDF, DXF SHEET and SAVE DXF entries. Compare the PDF count with successfully processed drawings and DXF count with their combined sheet count.
- Start a multi-sheet drawing on its second sheet. Verify the correct sheet contents in each DXF, the already-active case on a single-sheet drawing, and restoration of the original sheet. A failed switch must never save the previous sheet under another name.

- Compile in SOLIDWORKS VBA. Re-run the assembly from the 0.1.1-beta test (59 drawings opened; all failed during SetSheets). Confirm PDFs now publish and DXFs publish separately, with all candidate outcomes logged.
- Open a drawing with several sheets, including a draft view on a non-active sheet. Close it and run the macro. Confirm the PDF contains every sheet, DXFs contain one sheet each, and visible geometry is high quality. Compare native drawing timestamps and display settings after reopening.
- Test draft and precision drawings already open, including a draft view on a non-active sheet. Confirm preflight stops before any output, lists the affected drawings and logs full paths, then succeeds after closing them and rerunning. Confirm precision-only and unrelated open drawings do not block the run. Check that no macro prompts interrupt export, including on errors.
- Confirm weld-symbol-only assemblies match the STEP exporter with its optional weld-symbol check enabled, and ordinary parts remain Parts.
- Check duplicate models, missing drawings, two same-name source files, existing STEP/PDF/DXF files, repeat exports and Esc cancellation. Verify original DXF preferences restored. Inspect representative DXFs against drawing scale and layout.

Static source/API review only. SOLIDWORKS compilation and runtime tests of this release are pending. Not approved for production use.

Please notify Kasey Groen of any issues with this macro.
