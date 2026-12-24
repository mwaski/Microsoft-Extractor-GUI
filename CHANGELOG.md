# Changelog

Development history; these entries describe repository milestones, not published releases.

## 0.2.5 — Automated MES compatibility testing (development)
- Parse pinned upstream source contracts without importing MES; inspect actual synthetic GUI command previews and report findings.
- Add compatibility report to CI quality artifacts, optional strict mode and baseline drift comparison.
- Three integration regression cases. CI report initially advisory; live validation and independent binary inspection remain deferred. No new authentication or API permissions.

## 0.2.4 — Additional compatible commands (development)
- Add informational Get-LicenseCompatibility using existing Graph application permissions.
- Exclude Azure ARM commands, targeted Entra applications (unsupported app-only ownership API), and legacy mailbox audit. See docs/COMMAND-COMPATIBILITY.md.
- Three offline regression cases; no new authentication or API permissions. Live validation pending.

## 0.2.3 — Existing command parameter coverage (development)
- Expose OAuth permission-type switches, email EML/TXT output, and Mail Items Accessed Yes/No output with mandatory UTC dates.
- Add optional Admin/Mailbox audit dates and decimal intervals; apply Show-MailboxRules user and logging options.
- Restrict Entra and mailbox audit output formats to upstream support; warn about unsupported formats and Mail Items Accessed search caps.
- Eight offline regression cases; no authentication or permission changes. Live tenant validation pending.

## 0.2.2 — UAL parameter coverage (development)
- Add Graph UAL existing search ID, custom search name and JSON AuditDataOnly controls; reject conflicting resume filters.
- Use explicit UTC calendar dates and apply chosen range to classic UAL; fix decimal-minute interval and validate target events.
- Make Quick UAL result limit configurable (1–5000). Preserve staging, authentication and permissions.
- SkipDownload deferred because it is absent in the installed MES 4.1.0 audit. Live tenant testing remains outstanding.

## 0.2.1 — Phase 2 collection accuracy (development)
- Remove unsupported Get-ProductLicenses from the MES 4.1.0 command builder.
- Preserve verified comma-separated user handling for three Exchange functions; fix email and message download switches and relative UAL UTC timestamps.
- Set Graph UAL split-file threshold to 250,000 events; replace Graph triage preset mode with limited Quick UAL via existing Exchange authentication.
- Add offline regressions; live collection and Windows build validation remain required. No permission or authentication changes.

## 0.2.0 — Initial public beta candidate (unpublished)
- Consolidates the certificate-authenticated command builder, module management, pre-collection health checks, collection reporting, and Windows interface refinements.
- Automated distribution will explicitly mark this version as a pre-release; the executable, MIT license and third-party notices are covered by the software checksum manifest.
- Earlier versions underwent live tenant testing by the maintainer; the latest changes have not yet been retested end to end. Evidence completeness and integrity are not independently established.
- See [beta release notes](docs/RELEASE-NOTES-0.2.0.md) for scope, risks and feedback guidance.

## 0.1.7 — Branding and documentation
- Consistent navy/cyan M.E.G. branding, embedded WPF icon, multi-resolution executable icon generated in CI, About tab and version display.
- Updated README, quick start, user guide, troubleshooting and release checklist.
- Collection report version follows the application version.

## 0.1.6 — Collection reporting
- Optional case and examiner metadata; per-phase JSON/HTML summaries, UTC timestamps, observed command outcomes and output statistics.
- Conservative reporting, sanitized errors and non-overwrite behavior.

## 0.1.5 — Health checks
- Advisory readiness tab, local checks, optional read-only cloud checks and four-state reporting.

## 0.1.4 — Code quality
- Helper naming, cleanup safeguards, output contract and documented analyzer exceptions.

## 0.1.3 — Security and authentication
- Certificate and tenant identity safeguards, read-only permission read-back and diagnostic protection.

## 0.1.2 — Error handling
- Explicit failures, staging preservation and safer evidence transfer.

## 0.1.1 — Automated quality
- Offline regression tests and analyzer quality gate.

## 0.1.0 — Build and release infrastructure
- Windows x64 executable compilation, versioned artifacts, software checksums and tag-gated release workflow.

Evidence hashing remains deferred. No release is implied by any of these entries.