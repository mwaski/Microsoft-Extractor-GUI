# Troubleshooting

| Symptom | Safe next step |
| --- | --- |
| No tenant appears | Refresh; inspect the configured root and Config/m365Config.json for malformed JSON or missing fields. Preserve original files. |
| Certificate missing or expired | Check CurrentUser/My for matching thumbprint, dates and private key association. Do not automatically rotate or delete credentials. |
| Graph connection denied | Verify intended tenant/app, certificate association, module compatibility and consent read-back. Review tenant sign-in logs with an authorized administrator. |
| Exchange connection denied or unverified | Check organization/domain, app identity, ExchangeOnlineManagement version and actual role/authorization. Do not add grants blindly. |
| Permission read-back incomplete | Treat as UNVERIFIED; review the existing permission audit and authorized read access. |
| Graph UAL BadRequest on Windows PowerShell 5.1 | Check PowerShell 7 availability and module paths; rebuild and retry an approved narrow collection. |
| Module missing | Inspect current runtime module paths and approved package sources. Discovery is not successful import. |
| Output unwritable or disk warning | Choose an existing writable directory; check free space and expected collection size. |
| No report | Review console and staging/output locations. Launch, directory initialization, abrupt termination or report write failure can prevent creation. |
| Partial report or transfer failure | Preserve staging and destination files, review failed/unattempted commands and reconcile before recollection. |
| HTML displays escaped text | Read the accompanying JSON for structured values. HTML escaping prevents markup injection. |

Use -ShowConsole to retain the source GUI console when appropriate. Do not disclose raw credentials, case contents or tenant identifiers in public bug reports. Existing upstream diagnostics may contain sensitive material; redact locally. Report the M.E.G. version, runtime, module versions, sanitized symptoms and synthetic reproduction steps.

See [security review](SECURITY-REVIEW.md) and [collection reporting](COLLECTION-REPORTING.md).