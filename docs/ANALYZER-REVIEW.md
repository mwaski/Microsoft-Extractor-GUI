# PSScriptAnalyzer review — PR #6

Baseline: Build #34, commit c1290f6, independently inspected quality archive SHA-256 d5c93c6d3539284945e433075d337fb331cd32d7b47b9167838b37f8c607539a. 123 warnings, 1 informational finding, 0 errors (down from 140 warnings in Build #32). This document records dispositions, not rule suppressions.

| Rule / affected functions | Disposition |
| --- | --- |
| PSAvoidUsingWriteHost (108) | Retain intentional color-coded host messages in the embedded installer and generated collection windows. Review future diagnostics individually; indiscriminately replacing host output with pipeline objects can alter function return values and GUI/worker behavior. Not a blanket exemption for new code. |
| PSReviewUnusedParameter (NewCert, ConfigRoot) | Retain parameters: consumed by the GUI installer launch/event handlers and path resolution. AST-based analysis can miss use across scopes. |
| PSUseShouldProcessForStateChangingFunctions (Set-Status, Update-TenantButtonState, Update-ExpanderState, Update-UalRangeFieldState, Update-TenantList, Set-TenantField) | GUI state/display changes, not destructive external operations. Preserve normal event-driven updates; adding confirmation to routine display refreshes is inappropriate. |
| PSUseShouldProcessForStateChangingFunctions (New-CommandText, New-StagedCommand) | Rename to Get-CommandText and Format-StagedCommand: build preview/script text, do not execute the emitted commands. Get-CommandText also updates GUI validation feedback. |
| PSUseShouldProcessForStateChangingFunctions (Start-AsyncTask) | Starts a GUI worker, including read-only tasks; caller handles consent for mutation. Do not gate all background activity or assume this makes worker mutations safe. Future review should ensure individual destructive operations retain explicit consent. |
| PSUseShouldProcessForStateChangingFunctions (Set-ApiPermissions, New-M365Application) | Genuine tenant-mutating functions, deferred: existing explicit tenant authorization is preserved, and introducing a partial WhatIf path can leave a broken provisioning workflow. Requires end-to-end installer design and live tenant validation; no permission or grant changes in PR #6. |
| PSUseSingularNouns (Test-PathExists) | Rename to Initialize-OutputDirectory because it creates directories. Add actual ShouldProcess guard and regression tests. |
| PSUseSingularNouns (Set-ApiPermissions) | Retain name and exact implementation within permission-sensitive code, pending separately authorized review. |
| PSUseOutputTypeCorrectly (Remove-OldModuleVersion) | Declare hashtable output and test runtime contract. |

Module cleanup and stale temporary script removal already support ShouldProcess. No analyzer rule disabled or warning threshold loosened. The remaining intentional findings continue to appear in CI; exact final counts depend on the next report. GUI behavior and live tenant operations still need interactive testing before public release.
