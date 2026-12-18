# Recursive STEP Export

Version 5.1. SOLIDWORKS VBA7 (64-bit).

## Run

1. Open a resolved assembly in SOLIDWORKS.
2. Open the VBA macro editor and create or edit a macro. Import `Recursive_STEP_Export.bas` as a standard module, with the SOLIDWORKS type libraries referenced. Remove any older copy of the module to avoid duplicate entry points.
3. Run `main` and select an existing destination folder.

Exports are named `<model name> - YYYYMMDD.STEP`. The macro verifies the STEP header and end marker, retries failures, and preserves existing outputs until verified replacements are installed. It skips suppressed components, Toolbox parts, duplicate external paths, duplicate virtual parts, and promoted and virtual assembly occurrences (while traversing their children). The active top-level assembly is exported. It uses the loaded active configurations and does not save native CAD documents. An export log is written to the destination.

## Validation

Version 5.1: the supplied SOLIDWORKS test log reported 100 verified exports, zero failures and zero retries. Verification checks file structure, not geometry.
