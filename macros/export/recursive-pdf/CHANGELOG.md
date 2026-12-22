# Changelog

## 1.0.0 (2026-12-22)

- Apply the existing bold red completion-report formatting to the Failures summary label, including zero failures.
- Preserve the export, validation, retry, staging, overwrite protection and clipboard behavior from 0.2.9-beta.
- Network Tests 11 and 12 on 0.2.9-beta verified 52 and 490 exports respectively, with zero final failures or warnings; Test 12 recovered three initially missing PDFs.
- Reported v1.0.0 candidate validation: 26 PDFs, 26 DXFs, zero failures, zero warnings and four missing drawings on a clean run. An injected export failure was reported and copied; the Failures label appeared red at both zero and one.
- Candidate mapping confirmed by the user: FC /B established byte identity between the saved candidate and its fresh copy. The copy was reopened in SOLIDWORKS Macro Edit and its module exported. FC /W /C comparison with branch source differed only by the VBA-generated Attribute VB_Name line. This establishes normalized source equivalence without asserting byte identity of the exported source.
- Approved for production release. Local executable deployment remains unverified. Additional regression scenarios are documented in the README.

## 0.2.9-beta (2026-12-22)

- Retry missing staged PDFs with up to two additional SOLIDWORKS saves using distinct staging names. Retain existing validation delays, publication checks and overwrite protection.
- Add a bold red FAILED EXPORTS heading and Copy failed list for unresolved drawing and output failures. Include format, sheet where applicable and reason.
- SOLIDWORKS compilation and network testing pending.

## 0.2.8-beta (2026-12-21)

- Retain existing PDF structure checks and add up to three one-second retries after initial failure on staged PDF validation or transient publication errors. Revalidate before each move. Do not retry SOLIDWORKS SaveAs or overwrite target files.
- Log precise validation and publication failures, retry attempts and recovered PDFs. Preserve the staging directory after a final PDF failure.
- Network Test 09 on 0.2.7-beta: 243 PDFs, 245 DXFs, two PDF validation failures, zero permission-denied errors. SOLIDWORKS compilation and runtime testing of 0.2.8-beta pending.

## 0.2.7-beta (2026-12-21)

- Add elapsed time from folder confirmation through cleanup to the report and log, and format both issue headings in bold red with Windows Rich Edit. Keep both clipboard actions and plain-text fallback.
- Share the drawing view array between weld-symbol and quality checks. Reuse occurrence metadata, retain per-occurrence parent BOM validation, and make the second diagnostic lookup optional (LOG_OUTER_BOM).
- Skip unnecessary DXF setting writes, check restoration, log activation warnings, and isolate mid-run logging problems from export results. Restrict staging cleanup to a newly created, empty directory.
- Build issue lists with joined arrays and poll for cancellation during long annotation scans.
- SOLIDWORKS VBA compilation, runtime comparisons and performance measurements are pending.

## 0.2.6-beta (2026-12-18)

- Automatically check display dimensions for dangling geometry on every activated sheet and view before export. List affected drawings, sheets and counts with a dedicated clipboard button; log incomplete checks without blocking PDF/DXF exports.
- Make the source directly pasteable into VBA by removing the import-only module attribute.
- 0.2.5-beta runtime test: 56 PDFs, 57 DXFs, zero missing drawings, failures or warnings. The new dimension scan requires SOLIDWORKS compilation and runtime validation.

## 0.2.5-beta (2026-12-18)

- Rename the reserved VBA identifier `local` to `directComp` in both containing-assembly BOM lookup functions, correcting the syntax error in 0.2.4-beta.
- No change to skip rules, BOM diagnostics or export behavior. SOLIDWORKS compilation and runtime verification pending.

## 0.2.4-beta (2026-12-18)

- Skip promoted assembly occurrences after traversing eligible descendants, using the referenced configuration's BOM display property.
- Evaluate part BOM exclusion in the direct containing assembly configuration; match the local component identity before reading its exclusion flag.
- Log the full occurrence, parent file, parent and part configuration names, and direct and outer-context BOM flags for each checked part.
- Report promoted assemblies separately. Preserve the existing eligibility, output and completion report behavior.
- Runtime validation pending against the 0.2.3-beta test (57 PDFs, 58 DXFs, 10 missing drawings).

## 0.2.3-beta (2026-12-18)

- Filter Toolbox parts, virtual parts/assemblies, BOM-excluded parts, envelopes and suppressed components. Continue through virtual assemblies to eligible external descendants.
- Apply occurrence-specific BOM eligibility before deduplication using the parent assembly configuration.
- Place multi-sheet DXF sheet numbers after the export date.
- Provide a scrollable completion report, grouped unique missing drawings, clipboard copy and skip counters.
- SOLIDWORKS compilation and runtime testing pending.

## 0.2.2-beta (2026-12-18)

- Replace quality-check sheet activation with GetViews traversal after 59 activation failures in 0.2.1-beta. Verify sheet count and skip the sheet object in each group.
- Reuse the active sheet where possible and verify its name after switching for DXF export and restoration. Log requested, previous and actual sheet names and activation results.
- Log per-sheet view counts and conversion results. Use zero/nonzero checks for SOLIDWORKS Boolean results and read back the DXF sheet preference.
- SOLIDWORKS compilation and runtime validation pending.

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
