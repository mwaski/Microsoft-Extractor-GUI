# M.E.G. — Microsoft Extractor GUI


A Windows GUI front-end for Microsoft 365 / Entra ID forensic log collection. M.E.G. provisions a hardened, certificate-authenticated Entra app registration in a tenant, then gives you a point-and-click command builder for the [Invictus-IR Microsoft-Extractor-Suite](https://github.com/invictus-ir/Microsoft-Extractor-Suite) — so you can scope, preview, and run incident-response collections without hand-writing PowerShell.

---

## What it does

- **Tenant onboarding** — Creates an Entra ID app registration (`Microsoft Extractor GUI`) with a self-signed certificate, assigns the Microsoft Graph + Exchange Online application permissions needed for collection, and grants admin consent programmatically.
- **Command builder** — A categorized checklist of collection cmdlets (Exchange Online, Graph identity/devices/policies, audit logs, Unified Audit Log) that generates ready-to-run, correctly-quoted PowerShell commands.
- **Global & per-cmdlet options** — Configure output directory, encoding, date ranges, user filters, and cmdlet-specific parameters from the UI.
- **Unified Audit Log helpers** — Pull UAL via Graph (`Get-UALGraph`) by last-N-days, an explicit date range, or "pull all," with an optional **Triage mode** that filters to a curated operations list.
- **Setup / Update / Uninstall** — Install the required PowerShell modules (Microsoft-Extractor-Suite, Microsoft.Graph, ExchangeOnlineManagement), update them, or tear the app registration back down.
- **Pre-flight checks** — A "Test UAL" action confirms unified audit logging is actually enabled in the tenant before you build a collection.

## How it works

The GUI manages tenant configs under a `ConfigRoot` (default `C:\Microsoft_Extractor_GUI`), each holding the tenant's app ID, tenant ID, certificate thumbprint, primary domain, and output path. Collections authenticate to Graph and Exchange Online using the app's certificate — no interactive sign-in or stored secrets per run.

The installer logic is embedded in the same script (single source of truth) and is launched in its own elevated PowerShell window when you click **Install / Setup Tenant**.

## Windows downloads and releases

For published builds, visit [GitHub Releases](https://github.com/mwaski/Microsoft-Extractor-GUI/releases). If no release has been published yet, use the artifact from a successful [GitHub Actions build](https://github.com/mwaski/Microsoft-Extractor-GUI/actions).

Each release contains a versioned Windows x64 executable and a SHA256SUMS.txt file. The executable is a packaged Windows PowerShell application; PowerShell 7 and the collection modules are still required or recommended as described below. Builds are currently unsigned.

Verify the executable before launching it. For example, from the directory containing both downloaded files:

```powershell
$expected, $file = (Get-Content .\SHA256SUMS.txt -Raw).Trim() -split '\s+', 2
if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $expected) {
    throw 'Checksum mismatch'
}
```

### Maintainer release process

The application version is defined in the main PowerShell script as the MegVersion script variable and mirrored in the embedded installer's ScriptVersion variable. Update both to the same major.minor.patch value using a pull request, confirm the build and checksum verification jobs pass, and test the executable on Windows before merging. Then create and push a matching tag on the tested main commit, for example:

```bash
git checkout main
git pull --ff-only
git tag v0.1.0
git push origin v0.1.0
```

The existing build workflow compiles the tagged version, checks the Windows file version, verifies the downloaded checksum, and publishes the executable and checksum with generated release notes. A mismatched tag fails the build. Pull requests and ordinary main pushes never publish releases. GitHub Actions artifacts are temporary; published release assets remain available until removed. The example tag is illustrative; use the actual synchronized application and installer version.

## Requirements

- **Windows** with PowerShell.
- **PowerShell 7 (`pwsh`) is strongly recommended.** `Get-UALGraph` is known to fail with `BadRequest` under Windows PowerShell 5.1 (a JSON date-serialization bug). The GUI warns you when it falls back to `powershell.exe`.
- A tenant account with sufficient privileges to create an app registration and grant admin consent during setup (Global Administrator or equivalent).
- The following modules (the **M.E.G Setup** tab can install them for you):
  - `Microsoft-Extractor-Suite`
  - `Microsoft.Graph`
  - `ExchangeOnlineManagement`

## Usage

```powershell
# Normal launch (Commercial cloud)
.\Microsoft_Extractor_GUI.ps1

# Rotate the certificate on an existing app registration
.\Microsoft_Extractor_GUI.ps1 -NewCert

# Keep the console window visible behind the GUI (useful for debugging)
.\Microsoft_Extractor_GUI.ps1 -ShowConsole

# Use a custom config/output root
.\Microsoft_Extractor_GUI.ps1 -ConfigRoot "D:\Cases\Contoso"

# Show help
.\Microsoft_Extractor_GUI.ps1 -Help
```

### Typical workflow

1. **Install / Setup Tenant** — provision the app registration and certificate, grant consent.
2. **Test UAL** — confirm unified audit logging is enabled.
3. **M365 Command Builder** — tick the log collections you need.
4. **Global / Per-Cmdlet Options** — set the output directory, date range, and any parameters.
5. **Build Commands** — preview the generated PowerShell.
6. **Execute** — run the collection (in PowerShell 7 when available).

## Permissions requested

Setup assigns the following **application** (app-only) permissions and grants admin consent.

**Microsoft Graph**

| Permission | Purpose |
| --- | --- |
| `Application.ReadWrite.All`, `Application.Read.All` | Manage the app registration |
| `AuditLog.Read.All`, `AuditLogsQuery.Read.All` | Entra audit & sign-in logs, UAL via Graph |
| `Directory.Read.All` | Directory objects |
| `IdentityRiskEvent.Read.All`, `IdentityRiskyUser.Read.All` | Risk detections / risky users |
| `Mail.ReadBasic.All`, `Mail.ReadWrite` | Mail collection |
| `MailboxSettings.Read` | Mailbox rules / settings |
| `Policy.Read.All` | Conditional Access & policy posture |
| `UserAuthenticationMethod.Read.All` | MFA / auth methods |
| `User.Read.All`, `Group.Read.All`, `Device.Read.All` | Users, groups, devices |
| `RoleManagement.Read.Directory`, `RoleEligibilitySchedule.Read.Directory`, `RoleAssignmentSchedule.Read.Directory` | Role activity / PIM |
| `SecurityEvents.Read.All` | Security alerts / secure score |

**Office 365 Exchange Online**

| Permission | Purpose |
| --- | --- |
| `Exchange.ManageAsApp` | App-only Exchange Online connection |
| `Mail.ReadWrite` | Mail item access |

## Collections available

- **Exchange Online — Mailbox:** audit status, permissions, inbox rules (`Get-MailboxRules` / `Show-MailboxRules`)
- **Exchange Online — Audit logs:** `Get-AdminAuditLog`, `Get-MailboxAuditLog`, classic Unified Audit Log (`Get-UAL`)
- **Exchange Online — Email:** `Get-Email`, `Get-Attachment`, `Show-Email`
- **Exchange Online — Mail items accessed:** `Get-Sessions`, `Get-MessageIDs`
- **Exchange Online — Transport:** transport rules, 90-day message trace
- **Graph — Identity:** users, admins, MFA, risky detections/users, OAuth permissions
- **Graph — Devices & Groups:** devices, groups, group members, dynamic groups
- **Graph — Policies & Posture:** Conditional Access, security defaults, secure score, security alerts
- **Graph — Roles & Licenses:** role activity, PIM assignments, licenses
- **Graph — Logs:** Entra audit logs, Entra sign-in logs, mailbox rules via Graph
- **Unified Audit Log (Graph):** date-range / last-N-days / pull-all, with optional Triage mode

## Development and automated tests

Every PR, main build and release-tag build runs offline Pester regression tests and PSScriptAnalyzer before compilation. Tests parse the source and embedded installer, require matching version declarations, validate XAML structure, exercise collection parameter formatting and read synthetic tenant configurations in Pester's temporary TestDrive. They do not launch the GUI, authenticate to Microsoft 365, or modify a real tenant.

To run the same checks locally in Windows PowerShell 5.1:

```powershell
Install-Module Pester -RequiredVersion 5.7.1 -Scope CurrentUser -Force -SkipPublisherCheck
Install-Module PSScriptAnalyzer -RequiredVersion 1.24.0 -Scope CurrentUser -Force
.\tests\Invoke-QualityChecks.ps1
```

Failed tests and analyzer errors block compilation. Analyzer warnings and informational findings are retained for review rather than treated as a clean bill of health. The GitHub Actions quality artifact includes NUnit XML and analyzer JSON reports. Interactive GUI, authentication and end-to-end collection testing remain separate requirements before publishing a release.
