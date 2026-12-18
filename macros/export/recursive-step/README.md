# Recursive STEP Export

Version 5.5. SOLIDWORKS VBA7 (64-bit).

## Run

1. Open a resolved assembly in SOLIDWORKS.
2. Open the VBA macro editor and create or edit a macro. Import `Recursive_STEP_Export.bas` as a standard module, with the SOLIDWORKS type libraries referenced. Remove any older copy of the module to avoid duplicate entry points.
3. Run `main`. Choose whether to check drawings for weld symbols (off by default), then select an existing destination folder.

Exports are named `<model name> - YYYYMMDD.STEP`. The macro verifies the STEP header and end marker, retries failures, and preserves existing outputs until verified replacements are installed. It skips suppressed components, Toolbox parts, duplicate external paths, duplicate virtual parts, and promoted and virtual assembly occurrences (while traversing their children). The active top-level assembly is exported. It captures the loaded active configuration before activation, restores it if activation changes it, rebuilds after a restoration, verifies the active configuration immediately before STEP export, and does not save native CAD documents. An export log is written to the destination.

## Validation

Version 5.1: the supplied SOLIDWORKS test log reported 100 verified exports, zero failures and zero retries. Verification checks file structure, not geometry.

## Destination layout (5.4)

The macro creates or reuses three folders under the selected destination:

- `Parts/`: all SOLIDWORKS part documents, including weldments modeled as parts.
- `Assemblies/`: assembly documents that do not match either weldment rule.
- `Weldments/`: assembly documents with `IsAssyWeld` equal to `1` OR a description property containing the word `Weldment` (case-insensitive, whole word).

Both file-level custom properties and the captured export configuration's custom properties are checked. Any property name containing `Description` (case-insensitive) is treated as a description property, including Description, Description1 and Description2. Evaluated property values are preferred, with raw values as a fallback when unavailable. The first qualifying property determines the recorded classification reason. Part documents are never classified as weldments. If property access fails, the assembly export is reported as a failure rather than being silently misclassified.

The log remains in the selected destination. Temporary staging is separate for all three categories; empty staging folders are removed and non-empty recovery folders are retained. Pre-existing Assemblies and Weldments folders are not renamed, moved or deleted; use a fresh destination to avoid mixing earlier and new exports.

Version 5.2: the supplied SOLIDWORKS test log reported 99 verified exports (83 parts, 16 assemblies), one configuration mismatch failure and zero recovered retries. The destination split worked.

## Optional drawing check (5.5)

The startup options dialog has an unchecked "Check drawings for weld symbols" checkbox. It warns that drawing inspection significantly increases export time but improves classification accuracy for older assemblies and weldments. Cancel exits before export. If the host lacks the Windows TaskDialog API, a Yes/No/Cancel prompt provides the equivalent opt-in with No as the default.

When enabled, only assemblies that fail both custom-property criteria are checked. The macro looks for a same-named .SLDDRW beside the assembly, reuses a drawing if already open, otherwise opens it silently and read-only. It examines native weld-symbol counts across all sheets and views, stopping at the first match. A match routes the assembly to Weldments. The macro closes only drawings it opened and never saves them. Part drawings are never opened for classification. Drawings stored elsewhere, missing drawings, and welding notes or hand-drawn symbols are not detected; missing or unreadable drawings are logged and the assembly still exports to Assemblies. Unreadable drawings and close errors are reported in the summary.

V5.5 has not been tested in SOLIDWORKS. Validate the startup checkbox, option disabled/enabled, cancel, same-named drawing with and without native symbols (including a second sheet), existing open drawings, missing drawings, and drawing-open errors. Verify that the V5.4 export count remains unchanged and no part or already-matched weldment drawings are opened.

## Configuration recovery (5.3)

If activating a model changes its captured active configuration, the macro attempts to restore only the captured configuration, rebuilds it, and records the expected and actual configuration names. The active model and configuration are verified again immediately before SaveAs. If restoration, rebuild or verification fails, the normal retry/failure path applies. No native model is saved; the in-memory configuration and rebuild state can change.

Version 5.3: user reported the most recent export succeeded.

Version 5.4: successful SOLIDWORKS runtime test (2026-12-18): 100 verified STEP exports — 83 parts, 11 assemblies and 6 weldments — zero failures, zero retries, 2 min 54 s. All six weldments were classified by the file-level Description property; this run did not independently demonstrate the IsAssyWeld-only or configuration-specific rule. Further targeted testing: test a part with weldment properties, an ordinary assembly, an assembly with IsAssyWeld=1 only, an assembly with a description containing Weldment only, and an assembly satisfying both. Include configuration-level matches, lowercase text, multiple description fields and a negative case with IsAssyWeld=0. Confirm the total export count remains unchanged and inspect CLASSIFY WELDMENT and CLASSIFY ASSEMBLY log entries.
