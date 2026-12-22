# Recursive PDF and DXF Export

Version 1.0.0 release candidate (2026-12-22). SOLIDWORKS VBA7 (64-bit). Reported runtime validation completed; publication is pending confirmation of the saved candidate's source mapping.

## Run

1. Open a saved assembly in normal editing mode. Open `Recursive_PDF_Export.bas` on GitHub, use Copy raw file, and replace the code in a standard module of a separate VBA macro project with the SOLIDWORKS and SOLIDWORKS Constant type libraries referenced. The source starts with `Option Explicit` and contains no import-only attributes. Compile using Debug > Compile before running.
2. Run `main`. Select the same export root folder as Recursive STEP Export and click **Select Folder and Run Export**. The weld-symbol check is automatic. A standard folder picker is used if the modern picker is unavailable.
3. Preflight checks all already-open drawings in the export queue. If any require closure, the macro stops before exporting or creating category folders and lists the drawings to close. Close them manually and rerun. Full paths and reasons are in the log.
4. Review the completion summary and PDF and DXF Export Log. **FAILED EXPORTS** lists unresolved drawing paths, formats, DXF sheets where applicable and reasons. Use **Copy failed list** to copy just that section. The overall failure count also includes errors outside drawing export. If eligible models lack matching drawings, the completion window lists assemblies and parts separately and offers Copy missing list. The complete list and expected drawing paths are in the log. Drawings with dangling dimensions are listed by sheet and count, with a separate Copy broken dimensions button. Incomplete scans are listed separately; review these before releasing drawings. If the dialog cannot open, the macro opens the text log instead. Press Esc while SOLIDWORKS is foregrounded to stop at a safe boundary.

The completion window and log show elapsed time from folder confirmation through cleanup, including preflight. MISSING DRAWINGS, DRAWINGS WITH BROKEN DIMENSIONS and Failures appear in bold red, including zero-count summary labels. The FAILED EXPORTS section heading is also bold red when unresolved export failures are present. The report uses the Windows Rich Edit control, with a plain-text fallback. If an open log stops accepting writes, the macro continues and flags the incomplete log at completion. Initial log creation remains required.

## Scope and quality

- Exports the drawing of the active top-level assembly and each unique external part and assembly in the active, unsuppressed tree. The drawing must have the same basename as the model and reside beside it. Missing drawings are reported at completion and logged with full paths. Suppressed and envelope components (including their subtrees), Toolbox parts, virtual parts, and parts explicitly excluded from their containing assembly's table-based BOM in its referenced configuration are skipped. Virtual assemblies are skipped but their eligible nonvirtual descendants are traversed. Assemblies excluded from a BOM remain eligible because this filter applies only to parts. Each component occurrence is checked before deduplication, so a part eligible in any visited occurrence is exported once. Eligibility check errors are logged as failures. Promoted assemblies are skipped according to their referenced configuration, with eligible descendants still traversed. BOM exclusion is evaluated on the direct component in the containing assembly document and its referenced configuration. The macro matches the occurrence by local name, model path and referenced configuration, and logs the direct API result. Set the module constant `LOG_OUTER_BOM` to `True` to also record the outer-context diagnostic. It never determines eligibility. If it cannot verify a match or BOM flag, the occurrence is recorded as a collection failure rather than reported as a missing drawing. No configurations are switched or saved.
- Scans native weld symbols on every associated drawing. Parts remain Parts. Assemblies are classified as weldments when model properties qualify or native drawing weld symbols are found.
- Every sheet is activated and verified for an automatic dangling-dimension scan before export, using drawing-view annotations including the sheet itself. The scan counts display-dimension annotations reported as dangling by SOLIDWORKS, including hidden or suppressed dimensions returned by the API. It does not detect incorrect but still attached dimensions, and does not repair or save anything. Broken dimensions are reported but do not block export. Scan failures and partial scans are logged as warnings; the original sheet is restored before PDF export.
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

Multi-sheet example: one `PHND-081407 - 20261218.PDF`, with `PHND-081407 - 20261218 - Sheet 01.DXF`, `PHND-081407 - 20261218 - Sheet 02.DXF`, etc. The log maps each DXF to the actual sheet name. Date is captured once at run start. Existing outputs are preserved with numbered conflict suffixes. The STEP exporter and existing STEP files are untouched.

Each output is staged, checked for basic format markers and moved to the destination without overwriting. PDFs use the same minimum size, header and EOF checks as before. If a staged PDF fails validation or encounters a transient publication I/O error, the macro rechecks it after one second, up to three retries after the initial attempt. Only if the staged PDF is still missing after those checks does the macro repeat SaveAs, up to twice with fresh filenames in the same staging folder. Each new PDF gets the full validation cycle. SaveAs errors, existing invalid PDFs and target collisions do not trigger a fresh export. Each failed attempt identifies the operation, specific validation failure or I/O error, and staging path. Recovered PDFs are logged as PDF RECOVERED and counted only after publication. The staging directory is retained after a PDF failure even if no file is visible at cleanup. PDFs and DXFs are validated and published independently; a failure in one format does not prevent attempting the other. A cancellation or error can leave partial results and staged recovery files. The macro does not display interactive prompts during the export loop; it presents a preflight notice only when blocked, or a single completion summary otherwise. Silent SOLIDWORKS calls reduce native dialogs, but unexpected host dialogs remain a runtime-test item. Structural checks do not verify geometric accuracy, PDF page count, or DXF scale. Check warnings before releasing files.

## Validation evidence and remaining checks

- Network Test 11 on 0.2.9-beta: 26 PDFs and 26 DXFs verified, zero failures or warnings. All 26 dimension checks completed.
- Network Test 12 on 0.2.9-beta: 245 PDFs and 245 DXFs verified, zero final failures or warnings. Three initially missing staged PDFs were recovered on their second SaveAs attempt. All 245 dimension checks completed, with six broken dimensions reported across four drawings.
- Earlier beta tests established multi-sheet export counts and filename numbering, promoted assembly and BOM filtering. Test 12 also logged draft-view conversion and native weld-symbol classification.
- Reported v1.0.0 candidate clean run: 26 PDFs and 26 DXFs, zero failures, zero warnings and four missing drawings.
- A deliberately injected export failure was reported and the failed list was copied. The Failures summary label appeared red with both zero and one failure.
- An exported v1.0.0 VBA module matched the release-branch source after ignoring whitespace, case and the VBA-generated module attribute. This was a normalized text comparison. Byte identity was not established, and the mapping of that exported module to the saved candidate remains unconfirmed.
- The checklist below retains additional regression scenarios. Successful export counts alone do not verify page contents, DXF scale, source-file integrity, preference restoration, cancellation or collision behavior.
- Use only isolated network test destinations and stage within the selected network destination. Do not commit CAD files, exported files or test logs to this repository.

## Regression test checklist

- On a test share, simulate a missing staged PDF on the first save, then on the first two saves. Check PDF RE-EXPORT entries, distinct staging paths, one published PDF and no failed entry on recovery. With all three saves missing, expect one failed PDF entry and continued DXF processing.
- Check that a corrupt but visible PDF, a collision, a SaveAs error and cancellation do not trigger additional saves. Verify the failed list includes a failed DXF sheet and excludes recovered outputs. Confirm the button is absent on clean runs.

- With View PDF after saving off and PDF24 closed, run PHND-081450 again into a new empty network destination. Test 09 on v0.2.7-beta produced 243 PDFs, 245 DXFs, two PDF validation failures (PHND-035936 and PHND-022788), and no permission-denied errors. Compare counts and inspect PDF ATTEMPT FAILED, PDF RETRY, PDF RECOVERED and PDF FAILED entries. Preserve staged recovery files if any final failure remains.
- Verify no wait is added on successful PDFs, no existing destination is overwritten, no invalid or unreadable PDF is published, and a final failed PDF does not prevent the DXF export. Retry cancellation takes effect at the next safe boundary (at most one explicit one-second sleep, excluding I/O time).

- Compare the same assembly, active configuration and export settings against 0.2.6-beta in separate empty destinations. Compare names, sheet contents, classifications, counts and skip reasons. Repeat runs to assess timing under comparable cache conditions.
- Verify bold red labels, time and all three copy buttons on clean, missing-only, dangling-only and combined reports. Check a long list, Esc during a dense annotation scan, and a run crossing an hour.
- Start with DXF settings both matching and differing from the export settings. Check restoration after success, cancellation and a failed save. Review activation status warnings and confirm no automatic rebuild was added.

- Create known dangling dimensions on the first and second sheets (including a sheet-level dimension and a view dimension), plus valid dimensions and a dangling non-dimension annotation. Confirm only dangling display dimensions are counted, sheet names and counts are correct, copy buttons work independently, and PDF/DXF files still publish. Check a clean drawing, partial scan and cancellation, original-sheet restoration, and source file timestamps.

- Retest PHND-080156; BEAR-080257 should be skipped as promoted. Check the BOM CHECK entries for every PHND-080162 occurrence and the Tsubaki and seven PNEU-080802 parts. Verify the direct flags in the identified parent configurations against the SOLIDWORKS component properties. A part included in any eligible occurrence is still expected to have a drawing.
- Test a promoted and ordinary occurrence of the same assembly, and nested parent assemblies with multiple referenced configurations. Confirm the children are traversed and the assembly is exported only if it has a nonpromoted eligible occurrence.

- Test Toolbox, suppressed, envelope and BOM-excluded parts and virtual assemblies with external descendants. Verify an envelope assembly's children are skipped and the same part excluded in one configuration but included in another exports once. Verify BOM exclusion within nested assemblies whose referenced configurations differ from their active loaded configurations.
- Verify all missing eligible drawings appear once in the grouped completion report, including the top-level assembly when applicable. Check the clipboard list and full paths in the log. Test a large missing list, a run with no missing drawings, and cancellation.
- Verify a two-sheet drawing generates `PHND-080258 - 20261218 - Sheet 01.DXF` and `PHND-080258 - 20261218 - Sheet 02.DXF`; single-sheet DXF and PDFs retain the prior names.

- Repeat the 0.2.1-beta test where all 59 drawings failed before saving. Check QUALITY SHEET, HIGH QUALITY, SAVE PDF, DXF SHEET and SAVE DXF entries. Compare the PDF count with successfully processed drawings and DXF count with their combined sheet count.
- Start a multi-sheet drawing on its second sheet. Verify the correct sheet contents in each DXF, the already-active case on a single-sheet drawing, and restoration of the original sheet. A failed switch must never save the previous sheet under another name.

- Compile in SOLIDWORKS VBA. Re-run the assembly from the 0.1.1-beta test (59 drawings opened; all failed during SetSheets). Confirm PDFs now publish and DXFs publish separately, with all candidate outcomes logged.
- Open a drawing with several sheets, including a draft view on a non-active sheet. Close it and run the macro. Confirm the PDF contains every sheet, DXFs contain one sheet each, and visible geometry is high quality. Compare native drawing timestamps and display settings after reopening.
- Test draft and precision drawings already open, including a draft view on a non-active sheet. Confirm preflight stops before any output, lists the affected drawings and logs full paths, then succeeds after closing them and rerunning. Confirm precision-only and unrelated open drawings do not block the run. Check that no macro prompts interrupt export, including on errors.
- Confirm weld-symbol-only assemblies match the STEP exporter with its optional weld-symbol check enabled, and ordinary parts remain Parts.
- Check duplicate models, missing drawings, two same-name source files, existing STEP/PDF/DXF files, repeat exports and Esc cancellation. Verify original DXF preferences restored. Inspect representative DXFs against drawing scale and layout.

## Release status

The candidate has the reported clean-run, failure-report and formatting results above. Publication remains on hold until the saved candidate is confirmed to correspond to the exported module. No executable deployment or byte-for-byte source identity is asserted.

After the candidate mapping is confirmed, record that confirmation and update the release status in this README, the changelog and the repository index. Verify the release-branch diff, merge the candidate into `main`, then create the macro-specific tag `recursive-pdf-v1.0.0` and publish the GitHub release at the verified commit. The repository artifact is `Recursive_PDF_Export.bas`; local SOLIDWORKS macro deployment and cleanup are handled separately. No production executable path is established in this repository.

Please notify Kasey Groen of any issues with this macro.
