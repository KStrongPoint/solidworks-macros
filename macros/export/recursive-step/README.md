# Recursive STEP Export

Production release 1.0.0 (2026-12-18). SOLIDWORKS VBA7 (64-bit).

## Run

1. Open an assembly in normal editing mode in SOLIDWORKS.
2. Open the VBA macro editor and create or edit a macro. Import `Recursive_STEP_Export.bas` as a standard module, with the SOLIDWORKS type libraries referenced. Remove any older copy of the module to avoid duplicate entry points.
3. Run `main`. Select an existing destination folder and optionally check drawings for weld symbols in the same dialog (off by default). Choose **Select Folder and Run Export**. Press Esc during export to request a safe stop.

Exports are named `<model name> - YYYYMMDD.STEP`. The macro verifies the STEP header and end marker, retries failures, and preserves existing outputs until verified replacements are installed. It skips suppressed components, Toolbox parts, duplicate external paths, duplicate virtual parts, and promoted and virtual assembly occurrences (while traversing their children). The active top-level assembly is exported. It captures the loaded active configuration before activation, restores it if activation changes it, rebuilds after a restoration, verifies the active configuration immediately before STEP export, and does not save native CAD documents. An export log is written to the destination.

## Rebuild checks and limitations

The macro resolves lightweight components, forces a rebuild, and checks each unique loaded model and active or referenced configuration in the unsuppressed assembly tree. It may temporarily switch configurations and rebuild in memory. It attempts to restore each original configuration. An out-of-date status triggers a rebuild. Remaining SOLIDWORKS What's Wrong warnings or errors, failed rebuilds and inability to inspect a required component stop the batch. There is no separate missing-reference scan. Review the scrollable list and log, correct the issues and rerun. A validation failure before staging leaves only the run log. A late validation failure can leave staged files for inspection. No publication occurs in either case.

Use one writer per destination. Existing names are indexed once per folder when publishing. The weld-symbol checkbox has a short label with the full explanation displayed as separate text in the same visual group. Only verified replacements qualify for cleanup of the matching English header-only STEP processor log. Other diagnostics and recovery files remain in the staging tree. Please notify Kasey Groen of any issues with this macro.

### Regression checklist for future revisions

Compile in the VBA editor and use a test destination with copies of earlier exports. Confirm a stale clean assembly rebuilds and succeeds. Introduce a yellow feature warning and red mate error in different nested models, then confirm both appear in the popup and log and existing files remain untouched. Check configuration restoration where practical. Test Esc, both drawing settings, same-day and older archives, and retained diagnostic files. Dedicated filename-conflict and multiple-reference-configuration geometry tests are deferred per the project owner. Compare representative STEP geometry and counts to the source assembly.

### Baseline and verification

The December 18 version 5.6.1 run took 43m45s with drawing checks enabled. It verified 313 parts, 38 assemblies and 37 weldments and archived 388 prior exports with no retries or failures. Staging finished after 42m19s. The folder index targets publication cost. Mandatory validation adds work. Beta 0.1.0 passed SOLIDWORKS runtime testing; see the torture-test results below. Static checks and independent filename and cleanup simulations do not establish CAD geometry accuracy.

### Beta torture-test results (2026-12-18)

Five 0.1.0-beta run logs: a red mate error and 130 yellow warnings prevented all exports; an Esc cancellation retained 109 staged files and published none; three completed runs each exported 117 verified files without retries or failures. Same-day repeat archiving and archive collision numbering worked. With drawing checks enabled, three models changed category, exposing three superseded files in Assemblies. ZIP inspection confirmed 120 active files, 231 archived files and 109 staged files from the cancelled run.

0.2.0-beta passed the final SOLIDWORKS regression test on December 18. The full run took 3m46s: 116 component configurations checked without issues, 117 STEP exports verified (93 parts, 11 assemblies, 13 weldments), 120 prior exports archived, zero failures and zero retries. The three superseded assembly exports were archived in their original category. Independent ZIP inspection confirmed exactly 117 current STEP files with matching logged sizes and valid STEP headers and end markers, and all 351 accumulated archive files matched log entries. Another Esc test retained five staged files and published none. No staging folder remained from the completed run.

Version 1.0.0 promotes that tested macro with version-label changes only. The project owner approved production release. Dedicated same-name source conflict and multiple-reference-configuration geometry tests were deferred. Prior-date archiving and I/O-failure rollback were not independently demonstrated in Beta runtime testing. File structure and size checks do not validate geometry. The picker layout has not been independently visually verified from the logs.

## Validation

Version 5.1: the supplied SOLIDWORKS test log reported 100 verified exports, zero failures and zero retries. Verification checks file structure, not geometry.

## Destination layout (5.4)

The macro creates or reuses three folders under the selected destination:

- `Parts/`: all SOLIDWORKS part documents, including weldments modeled as parts.
- `Assemblies/`: assembly documents that do not meet the weldment classification criteria.
- `Weldments/`: assembly documents with `IsAssyWeld` equal to `1`, a description property containing the word `Weldment` (case-insensitive, whole word), or a weld symbol detected by the optional drawing check.

Both file-level custom properties and the captured export configuration's custom properties are checked. Any property name containing `Description` (case-insensitive) is treated as a description property, including Description, Description1 and Description2. Evaluated property values are preferred, with raw values as a fallback when unavailable. The first qualifying property determines the recorded classification reason. Part documents are never classified as weldments. If property access fails, the assembly export is reported as a failure rather than being silently misclassified.

The log remains in the selected destination. Temporary staging is separate for all three categories; empty staging folders are removed and non-empty recovery folders are retained. Pre-existing Assemblies and Weldments folders are not renamed, moved or deleted; use a fresh destination to avoid mixing earlier and new exports.

Version 5.2: the supplied SOLIDWORKS test log reported 99 verified exports (83 parts, 16 assemblies), one configuration mismatch failure and zero recovered retries. The destination split worked.

## Conflicts, archiving and cancellation (5.6)

All valid exports are staged separately before final publication. Models with the same output stem in the same destination folder receive " - conflict 01", " - conflict 02", etc. after the date. The final summary warns about conflicts and the log identifies each source and output. No conflict prompt interrupts export.

Once all staged replacements in a publication group verify, prior dated STEP exports for that exact stem, including earlier conflict-numbered versions, are moved to the Archive subfolder of their original category. Parts are checked only against Parts. Assembly documents are checked against both Assemblies and Weldments, so a change of classification does not leave superseded exports in the other folder. Same-stem assembly and weldment candidates in one run are published as one transaction, retaining their respective target folders and any same-folder conflict numbering. Each archive filename ends in " - OLD"; archive collisions use an additional numerical suffix before OLD. The macro does not archive unrelated filenames or existing archives. Earlier exports are identified by filename stem and date, not by stored source path; unrelated historical assembly models sharing the same stem cannot be distinguished. If final publication fails, it attempts to return newly installed files to staging and restore prior files from Archive; rollback failures retain the recoverable files and are logged. If any member of a publication group fails to stage, its prior exports are not touched and verified group members are retained in staging for recovery.

Press Esc while SOLIDWORKS is foregrounded to cancel at a safe boundary. It does not abort an in-progress SOLIDWORKS save or publication transaction. If cancelled during staging, no new files are published or existing exports archived; verified staged files are retained. If cancelled during publication, the current group finishes and remaining staged files are retained. The final summary identifies cancellation and the log identifies the staging directory.

The folder picker, log, failure entries and completion/error message contain the support instruction to notify Kasey Groen of any macro issues. VBA compile-time or host-level crashes cannot be intercepted by macro code.

V5.6.1 checks for valid calendar dates and positive, correctly padded conflict numbers before archiving. If the combined picker fails, the log records the reason. Cross-folder archiving passed the 0.2.0-beta SOLIDWORKS regression test. Prior-date archiving and rollback under I/O failure have not been independently demonstrated in Beta runtime tests. Export staging requires additional disk space until publication completes.

## Optional drawing check (5.5)

The folder picker includes an unchecked "Check drawings for weld symbols" checkbox and the explanation "Improves weldment classification accuracy for older designs but significantly increases export time." Cancel exits before export. If the modern Windows folder picker is unavailable, the old two-dialog flow is used: the TaskDialog checkbox (or equivalent Yes/No/Cancel prompt) followed by Browse for Folder.

When enabled, only assemblies that fail both custom-property criteria are checked. The macro looks for a same-named .SLDDRW beside the assembly, reuses a drawing if already open, otherwise opens it silently and read-only. It examines native weld-symbol counts across all sheets and views, stopping at the first match. A match routes the assembly to Weldments. The macro closes only drawings it opened and never saves them. Part drawings are never opened for classification. Drawings stored elsewhere, missing drawings, and welding notes or hand-drawn symbols are not detected; missing or unreadable drawings are logged and the assembly still exports to Assemblies. Unreadable drawings and close errors are reported in the summary.

Beta torture testing exercised both drawing-check settings, cancellation, drawings with and without native weld symbols, and missing drawings. Drawing-open failures and the compatibility fallback were not independently demonstrated.

## Configuration recovery (5.3)

If activating a model changes its captured active configuration, the macro attempts to restore only the captured configuration, rebuilds it, and records the expected and actual configuration names. The active model and configuration are verified again immediately before SaveAs. If restoration, rebuild or verification fails, the normal retry/failure path applies. No native model is saved; the in-memory configuration and rebuild state can change.

Version 5.3: user reported the most recent export succeeded.

Version 5.4: successful SOLIDWORKS runtime test (2026-12-18): 100 verified STEP exports — 83 parts, 11 assemblies and 6 weldments — zero failures, zero retries, 2 min 54 s. All six weldments were classified by the file-level Description property; this run did not independently demonstrate the IsAssyWeld-only or configuration-specific rule. Further targeted testing: test a part with weldment properties, an ordinary assembly, an assembly with IsAssyWeld=1 only, an assembly with a description containing Weldment only, and an assembly satisfying both. Include configuration-level matches, lowercase text, multiple description fields and a negative case with IsAssyWeld=0. Confirm the total export count remains unchanged and inspect CLASSIFY WELDMENT and CLASSIFY ASSEMBLY log entries.
