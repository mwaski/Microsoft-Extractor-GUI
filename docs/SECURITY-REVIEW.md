# GitHub Actions security review

Reviewed 2026-12-22, PR #5, v0.1.3. No release or tag created.

## Existing controls
- Default token contents: read; only the tag-triggered release job has contents: write.
- PR workflow uses pull_request, not pull_request_target. Checkout does not persist credentials.
- Quality gate precedes compilation; separate runner verifies downloaded checksum.
- Release requires a tag matching the source version and a commit in main history.
- Pester, PSScriptAnalyzer and PS2EXE versions pinned; job timeouts set.
- No tenant secrets or live credentials needed in CI.

## Remaining supply-chain risks
- Actions checkout/upload/download use mutable v4 tags. Pin full upstream verified commit SHAs in a separate reviewed workflow change; do not guess hashes.
- PowerShell Gallery version pinning does not independently authenticate module packages; Pester installation uses SkipPublisherCheck. Investigate trusted package hashes/signatures and runner compatibility.
- GitHub-hosted runner images are mutable. Consider provenance attestations and signing before official release; checksums alone do not authenticate the publisher.
- Protect main and release tags using repository rulesets; require quality/build/verify checks. Repository settings were not inspected or changed.
- Review PR workflow changes before approval; restrict release permissions and consider protected release environments.
- Installed Microsoft-Extractor-Suite version is not pinned; audit upstream module and dependencies separately. Do not assume upstream error output is redacted.

## Application limitations
Installer logging redaction is best effort, not a guarantee against every secret format. Raw Graph error bodies omitted from targeted installer logs; upstream collection outputs, evidence, console errors outside Write-Log, and temporary scripts remain sensitive. Restrict local directory access. Certificate read-back compares exact public bytes, identity, active dates and prior key IDs, not successful token issuance. Nonreplacement fallback refuses reconstruction to avoid deleting unknown keys; explicit replacement requires confirmation. Live certificate rotation and collection integration testing remain necessary. No API permission changes authorized.
