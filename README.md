<p align="center"><img src="docs/assets/meg-banner.svg" alt="M.E.G. — Microsoft Extractor GUI" width="900"></p>

<p align="center">
  <img alt="Version: 0.2.0 beta candidate" src="https://img.shields.io/badge/version-0.2.0%20beta%20candidate-e39a36">
  <img alt="Platform: Windows x64" src="https://img.shields.io/badge/platform-Windows%20x64-287ca5">
  <img alt="Runtime: Windows PowerShell 5.1" src="https://img.shields.io/badge/runtime-PowerShell%205.1-287ca5">
  <a href="LICENSE"><img alt="Original source: MIT" src="https://img.shields.io/badge/original%20source-MIT-27824b"></a>
</p>

<h1 align="center">Simplify Microsoft 365 forensic collection.</h1>

<p align="center">An independent graphical front end for Microsoft-Extractor-Suite, built for digital forensics and incident response professionals.</p>

<p align="center"><a href="docs/QUICK-START.md">Quick Start</a> · <a href="docs/USER-GUIDE.md">User Guide</a> · <a href="docs/API-PERMISSIONS.md">Permissions</a> · <a href="https://github.com/mwaski/Microsoft-Extractor-GUI/releases">Releases</a></p>

> [!IMPORTANT]
> **v0.2.0 beta candidate — evaluation only.** Earlier versions have been tested against a live Microsoft 365 tenant by the maintainer; subsequent changes require end-to-end validation. No public release is implied by a successful build. Binary publication is pending review of upstream licensing. Use only in an isolated, authorized environment and review the [beta release notes](docs/RELEASE-NOTES-0.2.0.md).

## Overview

M.E.G. (Microsoft Extractor GUI) is an independent Windows PowerShell/WPF front end by Michael Waski for the [Invictus-IR Microsoft-Extractor-Suite](https://github.com/invictus-ir/Microsoft-Extractor-Suite). It helps authorized investigators configure certificate-based authentication, scope and preview collection commands, assess readiness and document execution. It complements an examiner's technical expertise and investigative judgment; it does not replace them.

<!-- Replace this placeholder with an authentic, sanitized main-interface screenshot after review. -->
> **Application preview:** A screenshot of the main interface will be added after review.

## Key features

| Feature | Purpose |
| --- | --- |
| **Tenant onboarding** | Provision an Entra application and certificate, request configured permissions and consent, and review permission read-back. Authorized administrative access required. |
| **Command builder** | Select Graph and Exchange collections, users, date ranges and filters; preview PowerShell before executing. |
| **UAL helpers** | Graph UAL date range, last-N-days, pull-all and triage filters; classic UAL via Exchange. |
| **Health Check** | Local readiness and optional read-only cloud probes with PASS, WARN, FAIL and UNVERIFIED results. |
| **Collection Report** | Per-phase HTML and JSON summaries, optional case and examiner, UTC timing and observed failures. |
| **Setup** | Install, update and remove collection modules; tenant uninstall is a separate cloud operation. |

## Collection capabilities

| Workload | Examples |
| --- | --- |
| Microsoft Entra ID | Audit and sign-in logs, users, groups, devices, MFA, risk and roles |
| Microsoft Graph | Email and attachments, OAuth grants, policies, licensing and security |
| Exchange Online | Mailbox auditing, permissions, rules, transport and message trace |
| Unified Audit Log | Graph and classic Exchange UAL with configurable filters |

Availability depends on tenant licensing, upstream compatibility, retention, and actual authorization.

## Application gallery

Authentic screenshots using synthetic or sanitized data will be added following review. These are placeholders, not screenshots of a functioning application.

| | |
| --- | --- |
| **Tenant configuration** — screenshot pending | **Command builder** — screenshot pending |
| **Health Check** — screenshot pending | **Collection Report** — screenshot pending |
| **Module management** — screenshot pending | **About M.E.G.** — screenshot pending |

## Getting started

### Requirements

- Authorized Windows x64 test workstation with Windows PowerShell 5.1.
- PowerShell 7 strongly recommended for Graph UAL collection.
- Microsoft-Extractor-Suite, Microsoft.Graph and ExchangeOnlineManagement, installed from approved sources. Setup also offers Microsoft.Graph.Beta.
- Separate authorized Microsoft 365 commercial test tenant and appropriate administrative authorization.

### Obtain and verify

When an approved binary release is available, use [GitHub Releases](https://github.com/mwaski/Microsoft-Extractor-GUI/releases). [Actions](https://github.com/mwaski/Microsoft-Extractor-GUI/actions) shows CI builds; a successful CI build is not a public release or operational approval.

For the v0.2.0 distribution, keep the executable, LICENSE.txt, THIRD-PARTY-NOTICES.txt and SHA256SUMS.txt together. Verify all three payload hashes using the [Quick Start](docs/QUICK-START.md). Builds are unsigned; do not bypass organizational application controls.

### Run from source

From the repository directory in Windows PowerShell 5.1:

```powershell
.\Microsoft_Extractor_GUI.ps1
.\Microsoft_Extractor_GUI.ps1 -ShowConsole
.\Microsoft_Extractor_GUI.ps1 -ConfigRoot 'D:\Cases\MEG'
```

The default configuration root is `C:\Microsoft_Extractor_GUI`. Protect configuration, certificate private keys and collected data. The embedded installer runs in a separate PowerShell window. Certificate replacement is an explicit administrative action, not routine troubleshooting.

### Basic workflow

1. Review the [permission audit](docs/API-PERMISSIONS.md) and [security review](docs/SECURITY-REVIEW.md); verify prerequisites and install required modules through Setup using approved repositories.
2. Configure an authorized tenant; verify the exact tenant ID and consent operations, and retain installer and read-back records.
3. Select the intended tenant and output directory, collection commands, date ranges and filters.
4. Perform readiness checks; investigate failures and unverified results.
5. Enter optional case information, build and review commands, then execute only within the approved scope.
6. Review output files, phase errors, upstream logs and HTML/JSON reports; independently reconcile expected records.

See the [Quick Start](docs/QUICK-START.md) and [User Guide](docs/USER-GUIDE.md) for details.

## Security and forensic considerations

> [!WARNING]
> Tenant setup can change cloud application registrations, credentials, grants and directory roles and requests broad permissions. Obtain explicit organizational authorization before use. Do not use a production tenant simply to test the application.

- Protect certificates, tenant configuration, reports and collected data; reports may contain sensitive case information and may be missing after abrupt termination.
- Health checks are advisory; permission read-back is not proof of effective authorization for every cmdlet.
- A completed command does not prove complete acquisition. Reports record observations and requested commands, not independently verified cloud-source authenticity or integrity.
- Evidence hashing is intentionally deferred. Software artifact checksums are separate from evidence integrity and do not establish publisher authenticity.
- Windows builds are unsigned; respect organizational execution controls.

## Documentation

| Guide | Description |
| --- | --- |
| [Quick Start](docs/QUICK-START.md) | Installation and first collection |
| [User Guide](docs/USER-GUIDE.md) | Tenant setup, collection, reporting and cleanup |
| [API Permission Audit](docs/API-PERMISSIONS.md) | Broad permissions and administrative consent |
| [Security Review](docs/SECURITY-REVIEW.md) | Security limitations and unresolved issues |
| [Health Checks](docs/HEALTH-CHECK.md) | Readiness validation |
| [Collection Reporting](docs/COLLECTION-REPORTING.md) | Execution reporting and interpretation |
| [Troubleshooting](docs/TROUBLESHOOTING.md) | Common failures and safe next steps |
| [Analyzer Review](docs/ANALYZER-REVIEW.md) | Static analysis findings |
| [Release Readiness](docs/RELEASE-READINESS.md) | Testing and publication requirements |
| [Beta Release Notes](docs/RELEASE-NOTES-0.2.0.md) | Candidate features and limitations |
| [Changelog](CHANGELOG.md) | Version history |

## Development and roadmap

Every PR targeting main runs offline Pester and PSScriptAnalyzer checks before compilation. Windows GUI and live tenant testing are separate requirements. Stable or production-ready releases require the complete validation gates. An evaluation-only beta requires explicit maintainer acceptance of documented risks, verified artifacts and separate publication authorization. See [release readiness](docs/RELEASE-READINESS.md).

| Version | Focus | Status |
| --- | --- | --- |
| v0.2.0 | Initial public evaluation beta | Candidate |
| v0.2.x | Community feedback and reliability | Proposed |
| v0.3.0 | Evidence integrity and verification | Proposed; currently deferred |
| v0.4.0 | Reusable collection profiles and case workflows | Proposed |
| v1.0.0 | Fully validated stable release | Long-term goal |

Roadmap items are proposals, not delivery commitments.

## Contributing

Feedback from the DFIR community is welcome. Report reproducible issues with the application version, runtime and module versions, sanitized errors and synthetic reproduction steps. Never upload credentials, tokens, private keys, tenant data or collected evidence.

## Acknowledgments and license

Developed by **Michael Waski (mwaski)**.

Special thanks to [Invictus-IR and the Microsoft-Extractor-Suite contributors](https://github.com/invictus-ir/Microsoft-Extractor-Suite), Markus Scholtes and Ingo Karstein for [PS2EXE](https://github.com/MScholtes/PS2EXE), and the PowerShell, WPF, Pester and PSScriptAnalyzer communities.

Original M.E.G. source code is [MIT licensed](LICENSE). Separately installed dependencies retain their upstream terms; PS2EXE hosting code is subject to separate terms described in [third-party notices](THIRD-PARTY-NOTICES.txt). Upstream licensing clarification remains pending for binary publication.

M.E.G. is an independent project, not an official Microsoft or Invictus-IR product. Its original shield/search icon is project branding, not a Microsoft logo.

---

<p align="center"><em>Built for the DFIR community.</em></p>
