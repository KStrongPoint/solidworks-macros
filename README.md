# SOLIDWORKS Macros

A collection of independent SOLIDWORKS automation macros.

## Organization

Each macro has its own directory under `macros/<category>/<macro-name>/`, with source (.bas), usage instructions, and a changelog. Export utilities belong in `macros/export/`. Add other categories as needed.

| Macro | Version | Description |
| --- | --- | --- |
| [Recursive STEP Export](macros/export/recursive-step/) | 1.0.0 | Recursively exports unique eligible assembly components and the top-level assembly. |
| [Recursive PDF and DXF Export](macros/export/recursive-pdf/) | 1.0.0 (candidate mapping pending) | Exports associated drawings to dated multi-sheet PDFs and separate sheet DXFs in the same Parts, Assemblies and Weldments folders. |

Git history preserves prior versions. Keep source files under stable names; do not commit CAD files, exported geometry, production logs, credentials or machine-specific settings.
