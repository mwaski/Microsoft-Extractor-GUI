# Phase 2.5 — additional command compatibility

Source review: MES commit 4bab62ca0bc0715b8fe304d08c172eeaf49127dd. No new authentication modes or API permissions authorized. Existing app-only Graph and EXO sessions remain unchanged. This is source and documentation review, not live authorization proof.

| Command | Disposition | Reason |
|---|---|---|
| Get-LicenseCompatibility | Include, informational | Get-MgSubscribedSku supports existing Directory.Read.All application permission. LogLevel exposed; output staging unchanged. Upstream declares OutputDir but does not use it in the inspected function. |
| Get-EntraApplicationsForSpecificUsers | Exclude | Calls Get-MgUserOwnedObject. Microsoft documents application permissions as unsupported on user ownedObjects. Upstream catches errors and could return incomplete ownership data; declared scopes alone are insufficient. Do not switch to delegated authentication. |
| Get-ActivityLogs | Exclude | Uses Get-AzAccessToken for management.azure.com and Azure subscription access; requires Azure context and authorization outside current collector. |
| Get-DirectoryActivityLogs | Exclude | Uses Azure Resource Manager token and management endpoint, outside existing Graph/EXO context. |
| Get-MailboxAuditLogLegacy | Exclude | Search-MailboxAuditLog is deprecated for cloud use; modern UAL already available. |

License compatibility uses SKU substring and service plan presence heuristics, not effective user license assignment or retention settings. It logs status rather than producing a dedicated evidence export. Review console/logs; never infer collection completeness or authorization from its status. Live tenant validation remains required.

## Sources
- [MES TriageFunctions](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/4bab62ca0bc0715b8fe304d08c172eeaf49127dd/Scripts/TriageFunctions.ps1)
- [MES Get-ProductLicenses](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/4bab62ca0bc0715b8fe304d08c172eeaf49127dd/Scripts/Get-ProductLicenses.ps1)
- [Microsoft user ownedObjects](https://learn.microsoft.com/en-us/graph/api/user-list-ownedobjects?view=graph-rest-1.0)
- [Microsoft user appRoleAssignments](https://learn.microsoft.com/en-us/graph/api/user-list-approleassignments?view=graph-rest-1.0)
- [Microsoft subscribedSkus](https://learn.microsoft.com/en-us/graph/api/subscribedsku-list)
- [Microsoft Search-MailboxAuditLog](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/search-mailboxauditlog)
