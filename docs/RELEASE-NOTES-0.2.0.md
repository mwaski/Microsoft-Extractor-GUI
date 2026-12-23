# M.E.G. v0.2.0 — Initial public beta

**Initial public beta.** Earlier versions have been tested against a live Microsoft 365 tenant by the maintainer. As with any beta, validate the current version in an isolated, authorized environment before relying on it for operational investigations or legal preservation.

M.E.G. (Microsoft Extractor GUI) is an independent Windows PowerShell/WPF front-end for the Invictus-IR Microsoft-Extractor-Suite. It is not an official Microsoft or Invictus-IR product.

## Features
- Graph and Exchange collection command builder with configurable dates, filters and per-cmdlet options.
- Certificate-based tenant setup and permission read-back, with separate administrative approval requirements.
- Advisory pre-collection health checks, including optional read-only cloud probes.
- Per-phase HTML and JSON collection reports, requested parameters, observed command outcomes, UTC timing and output statistics.
- Module management, structured module status display, compact Windows interface, and embedded multi-resolution icon.

## Validation and limitations
The preceding v0.1.7 Build #50 passed 84 offline regression tests with zero analyzer errors and 120 existing warnings. Windows GUI visual checks were performed on Build #49. Earlier versions were tested in a live tenant by the maintainer; subsequent changes have not yet been retested end to end. The v0.2.0 candidate must undergo its own artifact and GUI checks before publication.

The installer requests broad application permissions and may change cloud app registrations, credentials, grants and roles. Review the permission audit and security review before setup. Health checks and successful commands do not prove effective authorization for every operation, complete acquisition, or source integrity. Reports may be missing after abrupt termination and may contain sensitive case information. Evidence hashing is intentionally deferred. Upstream module compatibility, licensing, log retention and service availability affect results.

Release assets include the Windows x64 executable, LICENSE.txt, THIRD-PARTY-NOTICES.txt and SHA256SUMS.txt. Keep the notices with the executable; the manifest covers the executable and both notices. Original M.E.G. code is MIT licensed; PS2EXE hosting code is subject to the Microsoft Limited Public License 1.1, including its platform restriction. Separately installed collection modules retain their own terms.

Windows x64 builds are unsigned. SHA256SUMS.txt verifies software bytes against the accompanying manifest, not publisher authenticity or evidence integrity. Do not bypass organizational application controls.

## Getting started
Read the [quick start](https://github.com/mwaski/Microsoft-Extractor-GUI/blob/v0.2.0/docs/QUICK-START.md), [user guide](https://github.com/mwaski/Microsoft-Extractor-GUI/blob/v0.2.0/docs/USER-GUIDE.md), [permission audit](https://github.com/mwaski/Microsoft-Extractor-GUI/blob/v0.2.0/docs/API-PERMISSIONS.md), and [security review](https://github.com/mwaski/Microsoft-Extractor-GUI/blob/v0.2.0/docs/SECURITY-REVIEW.md). These tag-specific links will resolve only after the authorized tag exists.

## Feedback
Report reproducible issues through GitHub with the application version, runtime and module versions, sanitized errors and synthetic reproduction steps. Never upload tokens, private keys, tenant data or collected evidence. Credit: Michael Waski (mwaski), Invictus-IR Microsoft-Extractor-Suite and its contributors, and the upstream PowerShell and build-tool projects.
