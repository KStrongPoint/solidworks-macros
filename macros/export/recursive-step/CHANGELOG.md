# Changelog

## 5.6
- Combine folder selection and optional drawing check in the native Windows folder picker, retaining a compatibility fallback.
- Stage all candidates before publishing; number all same-folder filename conflicts and warn in the summary.
- Archive prior dated exports of the same stem in the same category, including conflicts, with unique OLD names.
- Verify replacements before archiving; rollback publication errors and keep recoverable staging.
- Add Esc cancellation at safe operation boundaries; log retained staging and cancellation.
- Include Kasey Groen support notice in startup dialogs, log and summary/error messages.
- Runtime validation pending.

## 5.5
- Add default-off startup checkbox for optional drawing weld-symbol classification, with equivalent Yes/No/Cancel fallback if the Windows task dialog is unavailable.
- Scan only assemblies without custom-property matches; check same-name adjacent drawings for native weld symbols on any sheet or view.
- Reuse already-open drawings, otherwise open silently read-only and close without saving.
- Log matches, missing drawings and inspection errors; retain export to Assemblies when evidence is unavailable.
- Preserve V5.4 folder routing and export logic. Runtime testing pending.

## 5.4
- Create Parts, Assemblies and Weldments folders; route assemblies by either qualifying weldment property rule.
- Inspect file-level and captured configuration custom properties using the evaluated value where available.
- Match description property names case-insensitively and match Weldment as a case-insensitive whole word.
- Log matching property and scope, isolate staging in all three categories, and retain prior export folders untouched.
- Preserve V5.3 configuration recovery and export verification.
- Runtime test passed: 100 verified exports (83 parts, 11 assemblies, 6 weldments), zero failures, zero retries. All six weldments matched Description; IsAssyWeld-only and configuration-specific classification still need targeted runtime tests.

## 5.3
- Restore the captured configuration if SOLIDWORKS changes it during activation.
- Verify restoration success, rebuild the restored configuration, and recheck the active model and configuration immediately before STEP export.
- Log expected/actual configuration names and restoration/rebuild results; fail closed if recovery cannot be verified.
- Reject a retry if its forced rebuild fails, including after an earlier configuration restoration.
- Preserve folder routing and no-native-save policy.
- User reported the most recent export succeeded.

## 5.2
- Create or reuse Parts and Assemblies and Weldments destination folders.
- Route exports by SOLIDWORKS document type; isolate staging by category.
- Preserve existing export logic and keep the log in the selected destination.
- Runtime test: 99 verified exports, one configuration-change failure; destination split successful.

## 5.1
- Baseline captured from the existing macro and its successful test run.
