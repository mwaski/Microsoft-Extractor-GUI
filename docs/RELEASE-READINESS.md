# Release readiness

A successful CI build is necessary but not sufficient. Record reviewer, exact commit, build run, date and test evidence for each gate. Leave unchecked items open.

- [ ] PR review: intended diff, permission declarations/grant logic unchanged unless separately authorized, both version declarations synchronized, report version consistent.
- [ ] Offline Pester suite passes; analyzer errors zero; compare warnings and review exceptions.
- [ ] Independently inspect downloaded quality XML/JSON; calculate software archive and executable SHA-256, compare manifest; inspect PE x64/version/icon resources.
- [ ] Windows GUI smoke test at normal and increased DPI; check all tabs, icon, About/version, command preview, optional metadata, console behavior and keyboard navigation.
- [ ] Authorized commercial test tenant: install/configure, exact tenant confirmation, certificate authentication and permission read-back, Graph and Exchange health checks, disconnect/cleanup.
- [ ] Representative Graph and Exchange collection commands with synthetic records; compare intended filters and expected outputs, exercise failures and partial reports, confirm no unsupported completeness claims.
- [ ] Test certificate replacement and uninstall only in disposable authorized tenant; confirm local evidence retained.
- [ ] Review broad permission risks, unresolved API/role mappings, signing and supply-chain controls documented in [security review](SECURITY-REVIEW.md). Decide whether remaining risks block release.
- [ ] Review license/attribution, guides and release notes. Builds are unsigned unless signing is separately implemented.
- [ ] Explicit release authorization; no tags or publication before approval.

## Local automated checks (Windows PowerShell 5.1)

```powershell
Install-Module Pester -RequiredVersion 5.7.1 -Scope CurrentUser -Force -SkipPublisherCheck
Install-Module PSScriptAnalyzer -RequiredVersion 1.24.0 -Scope CurrentUser -Force
.\tests\Invoke-QualityChecks.ps1
```

Use approved module sources; review publisher trust and repository controls. CI pins module versions and uploads quality reports. PS2EXE 1.0.17 compiles Windows x64 STA with generated icon. Build artifact checksums are software-only.

## Authorized release process

After all release-blocking gates are closed and explicit approval obtained, ensure main contains the tested commit with matching application and installer versions. Create and push a matching vMAJOR.MINOR.PATCH tag on that exact commit. The workflow verifies the tag version, main ancestry and downloaded checksum before publishing. PR and ordinary main builds do not publish. A tag must not be created simply to test compilation.

No live tenant or interactive Windows validation is implied by this document.