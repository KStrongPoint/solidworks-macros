# Changelog

## 5.3
- Restore the captured configuration if SOLIDWORKS changes it during activation.
- Verify restoration success, rebuild the restored configuration, and recheck the active model and configuration immediately before STEP export.
- Log expected/actual configuration names and restoration/rebuild results; fail closed if recovery cannot be verified.
- Reject a retry if its forced rebuild fails, including after an earlier configuration restoration.
- Preserve folder routing and no-native-save policy.
- Static review only; SOLIDWORKS runtime test pending.

## 5.2
- Create or reuse Parts and Assemblies and Weldments destination folders.
- Route exports by SOLIDWORKS document type; isolate staging by category.
- Preserve existing export logic and keep the log in the selected destination.
- Runtime test: 99 verified exports, one configuration-change failure; destination split successful.

## 5.1
- Baseline captured from the existing macro and its successful test run.
