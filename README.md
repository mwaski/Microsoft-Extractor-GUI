# M.E.G. — Microsoft Extractor GUI

**Microsoft 365 forensic collection for Windows.**

> **v0.2.0 beta candidate.** Earlier versions have been tested against a live Microsoft 365 tenant by the maintainer. This beta includes subsequent changes; validate the current version in an authorized environment before operational use. Review [beta release notes](docs/RELEASE-NOTES-0.2.0.md), permission requirements and organizational authorization before using setup.

M.E.G. is an independent PowerShell/WPF front-end by Michael Waski (mwaski) for the [Invictus-IR Microsoft-Extractor-Suite](https://github.com/invictus-ir/Microsoft-Extractor-Suite). It helps authorized investigators configure certificate-based app authentication, scope and preview collection commands, check readiness and document collection execution. It is not an official Microsoft or Invictus-IR product.

## Start here

- [Quick start](docs/QUICK-START.md): installation and first collection.
- [User guide](docs/USER-GUIDE.md): tenant setup, command builder, health checks, reports and cleanup.
- [Troubleshooting](docs/TROUBLESHOOTING.md): common failures and safe next steps.
- [Permission audit](docs/API-PERMISSIONS.md) and [security review](docs/SECURITY-REVIEW.md): existing broad permissions, unresolved issues and limitations.
- [Health checks](docs/HEALTH-CHECK.md), [collection reporting](docs/COLLECTION-REPORTING.md), [analyzer review](docs/ANALYZER-REVIEW.md).
- [Changelog](CHANGELOG.md) and [release readiness](docs/RELEASE-READINESS.md).

## What M.E.G. does

| Feature | Purpose |
| --- | --- |
| Tenant onboarding | Provision an Entra application and certificate, request configured permissions and consent; requires authorized administrative access. |
| Command builder | Select Graph and Exchange collections, users, date ranges and filters; preview PowerShell before executing. |
| UAL helpers | Graph UAL date range, last-N-days, pull-all and triage filters; classic UAL via Exchange. |
| Health Check | Local readiness and optional read-only cloud probes with PASS/WARN/FAIL/UNVERIFIED results. |
| Collection Report | Per-phase HTML and JSON summaries, optional case and examiner, UTC timing and observed failures. |
| Setup | Install, update and remove collection modules; tenant uninstall is a separate cloud operation. |

Collections include Entra audit and sign-in logs, users, groups, devices, MFA, risk, OAuth grants, policies, roles and licensing; Graph email and attachments; Exchange mailbox auditing, permissions, rules, transport, message trace and classic UAL. Availability depends on licensing, upstream compatibility and actual authorization.

## Downloads and requirements

Use a published [release](https://github.com/mwaski/Microsoft-Extractor-GUI/releases) if available, or a successful [Actions build](https://github.com/mwaski/Microsoft-Extractor-GUI/actions) for testing. No public release is implied by a successful build. Builds are unsigned Windows x64 executables. Keep LICENSE.txt and THIRD-PARTY-NOTICES.txt with the executable, and verify all three payload checksums before use; see the quick-start guide. Original M.E.G. code is [MIT licensed](LICENSE); bundled PS2EXE hosting code has separate terms in [third-party notices](THIRD-PARTY-NOTICES.txt).

Windows PowerShell 5.1 hosts the GUI. PowerShell 7 is strongly recommended for Graph UAL collection. Required modules include Microsoft-Extractor-Suite, Microsoft.Graph and ExchangeOnlineManagement; the Setup tab also offers Microsoft.Graph.Beta. Use a separate authorized test tenant before production deployment. Review the permission audit before granting access.

Source launch:

```powershell
.\Microsoft_Extractor_GUI.ps1
.\Microsoft_Extractor_GUI.ps1 -ShowConsole
.\Microsoft_Extractor_GUI.ps1 -ConfigRoot 'D:\Cases\MEG'
```

The default configuration root is `C:\Microsoft_Extractor_GUI`. Protect the configuration, certificate private key and collected data. The installer is embedded in the script and runs in a separate PowerShell window. Certificate replacement is an explicit administrative action, not routine troubleshooting.

## Forensic limitations

A completed command is not proof of complete acquisition. Health checks are advisory; read-back is not a guarantee of effective permission for every cmdlet. Reports record observations and requested commands, not independently verified cloud-source authenticity or integrity. Evidence hashing is intentionally deferred. Software artifact SHA-256 checksums are separate from evidence integrity.

## Development

Every PR runs offline Pester and PSScriptAnalyzer checks before compilation. Windows GUI and live tenant testing are separate requirements. See the [release-readiness checklist](docs/RELEASE-READINESS.md) for pinned tools, build verification and authorized tag publication. Stable or production-ready releases require the complete validation gates. An evaluation-only beta requires explicit maintainer acceptance of documented outstanding risks, verified build artifacts and separate publication authorization; see the release-readiness checklist.

## Credits

The collection engine is the Invictus-IR Microsoft-Extractor-Suite and its contributors. M.E.G. also uses Microsoft PowerShell modules, WPF, Pester, PSScriptAnalyzer and PS2EXE. Refer to each upstream project for its terms and licensing. The original M.E.G. shield/search icon is project branding, not a Microsoft logo.
