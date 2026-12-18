# Recursive PDF Export

Test release 0.1.1-beta (2026-12-18). SOLIDWORKS VBA7 (64-bit).

## Run

1. Open a saved assembly in normal editing mode. Import `Recursive_PDF_Export.bas` into a separate VBA macro project with the SOLIDWORKS and SOLIDWORKS Constant type libraries referenced.
2. Run `main`. In the destination window, set **Check drawings for weld symbols** to match the STEP export. It starts unchecked.
3. Select the same export root folder used by Recursive STEP Export and click **Select Folder and Run Export**. If Windows cannot show the combined picker, a separate options prompt appears before folder selection.
4. Review the completion summary and PDF Export Log. Press Esc while SOLIDWORKS is foregrounded to stop at a safe boundary.

## What it exports

- The drawing for the active top-level assembly, all nested assemblies and all parts in its active, unsuppressed assembly tree. Duplicate model paths and drawing paths are exported only once.
- A drawing is located by replacing the model's extension with `.SLDDRW` in the same folder. It exports all drawing sheets into one PDF. Differently named drawings or drawings stored elsewhere are not discovered.
- Suppressed occurrences and virtual/unsaved components have no exportable external drawing path in this workflow; virtual assembly children are still traversed. Unlike the STEP exporter, external promoted assemblies and Toolbox parts are eligible when drawings exist.
- Newly opened drawings are opened silently/read-only, and the macro attempts to close only these drawings. Already-open drawings are reused, including their in-memory edits. Native files are not saved.

## Compatible output

Select the same root as Recursive STEP Export. Existing folders are reused:

| Folder | Drawing type |
| --- | --- |
| Parts | Part drawings, including parts modeled as weldments |
| Assemblies | Ordinary assembly drawings |
| Weldments | Assembly drawings with qualifying weldment properties or, when enabled, a native drawing weld symbol |

The file-level and loaded active configuration property rules are copied from Recursive STEP Export v1.0.0: `IsAssyWeld=1`, or whole-word `Weldment` in a property whose name contains `Description`. The optional weld-symbol inspection uses all drawing views. Use the same setting and model/configuration state for both macros. A model classification error is reported rather than silently misclassifying it.

Example: `Parts/PHND-081407 - 20261218.PDF`. The date is the local date at the start of the run. A distinct existing file is never overwritten: if a target already exists, a ` - conflict 01` suffix (or next available number) follows the date, including same-day reruns. Previous PDFs are not archived in this beta. No STEP files are read, moved, deleted or written. A separate dated PDF export log in the root records candidate paths, classifications, missing drawings, warnings, failures and published files.

Each PDF is initially saved in a temporary staging folder and checked for a PDF header and EOF marker before publication. This is a basic structural check, not proof of page content or geometry. If cancelled, previously published PDFs stay in place; any staged or failed output is retained in the recovery folder. Existing native documents are not saved, although resolving components and loading/activating drawings can affect the current session. Opening or export warnings are recorded; investigate warnings before releasing drawings.

## Beta test checklist

- Confirm the checkbox starts unchecked on each run. Cancel the picker and confirm no files are created. Run with each setting and verify the log and classification of a drawing with only a weld symbol.

- Compile in the SOLIDWORKS VBA editor and run against a test assembly containing a nested assembly, a weldment, repeated parts, a suppressed part and a missing drawing.
- Confirm each existing drawing exports once, the top-level drawing is included and a multi-sheet PDF contains every sheet.
- Confirm Parts/Assemblies/Weldments placement against the STEP macro for both weld-symbol settings.
- Test promoted assemblies, virtual assembly children, Toolbox parts, different source paths with the same filename, pre-existing PDFs, same-day reruns, already-open drawings, unwritable destinations and Esc cancellation.
- Inspect representative PDFs and their sheets, review log warnings and confirm native CAD and existing STEP exports are unchanged.

Static source review only; SOLIDWORKS VBA compilation and runtime validation are pending. Not approved for production use.

Please notify Kasey Groen of any issues with this macro.
