# API permissions audit — read-only

2026-12-22 | M.E.G. 0.1.3 | PR #5 | source commit bc85f7ec913d72babc9c37741f1ffb66af4d2863, blob 65cb493c2ebb31fd30e7cebf1afc287c888f9298. Upstream main manifest declares 4.1.0. Source audit only; no live tenant inspected. No permission or role change approved.

## Microsoft Graph application permissions (persistent collector)

Resource 00000003-0000-0000-c000-000000000000. All 19 entries are Role, not Scope; admin consent required. GUIDs transcribed from M.E.G.; Microsoft reference is authoritative, but not all pairs individually verified. Risk is qualitative impact if credential compromised. Retain all pending controlled tests.

| Permission | Configured GUID | Observed upstream or M.E.G. usage | Risk / finding |
|---|---|---|---|
| Application.ReadWrite.All | 1bfefb4e-e0b5-418b-a88f-73c46d2cc8e9 | M.E.G. self-uninstall deletes app; no collection write need found | Critical; consider separate admin identity |
| Application.Read.All | 9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30 | Get-OAuthPermissionsGraph; Get-Devices declares it | High; retain |
| AuditLog.Read.All | b0afded3-3588-46d8-8b3d-9842eff778da | Entra audit/sign-in logs, groups, role activity, MFA reports | High; retain |
| AuditLogsQuery.Read.All | 5e1e9171-754d-478c-812c-f1755a9a4c2d | Get-UALGraph creates audit query jobs and reads results | High; retain |
| Directory.Read.All | 7ab1d382-f21e-4acd-a863-ba3e13f7da61 | Entra logs, admin users, groups, roles, licenses, grant visibility | High; assess overlap |
| IdentityRiskEvent.Read.All | 6e472fd1-ad78-48da-a0f0-97ab2c6b769e | Get-RiskyDetections and Get-RiskyUsers declare both risk scopes | High; retain |
| IdentityRiskyUser.Read.All | dc5007c0-2d7d-4c42-879c-2dab87571379 | Same, risky user data | High; retain |
| Mail.ReadBasic.All | 693c5e45-0940-467d-9b8a-1022fb9d42ef | Basic message metadata, excludes bodies/attachments | High; potential redundancy |
| Policy.Read.All | 246dd0d5-5bd0-4def-940b-0421030a5b68 | Conditional access and security defaults | High; retain |
| UserAuthenticationMethod.Read.All | 38d9df27-64da-44fd-b7c5-a6fbac20248f | Get-MFA | High; retain |
| User.Read.All | df021288-bdef-4463-88db-98f22de89214 | Users, admins, MFA, PIM, mailbox rules, licenses | High; retain |
| Group.Read.All | 5b567255-7703-4780-807c-7be8301ae99b | Groups, members, dynamic groups, PIM | High; retain |
| Device.Read.All | 7438b122-aefc-4978-80ed-43db9fcc7715 | Get-Devices enumerates devices and owner/user relationships | High; retain |
| Mail.ReadWrite | e2a3a72e-5f79-4c64-b1b1-878b674786c9 | Get-Email, Get-Attachment, Show-Email; upstream declares write scope but inspected requests use GET | Critical; retain pending compatibility test |
| RoleManagement.Read.Directory | 483bed4a-2ad3-4361-a73b-c83ccdbdc53c | Directory role enumeration; overlaps Directory.Read.All | High; review overlap |
| SecurityEvents.Read.All | bf394140-e372-4bf9-a898-299cfc7564e5 | Secure score and upstream security alerts scope declaration | High; alerts V2 mismatch below |
| RoleEligibilitySchedule.Read.Directory | ff278e11-4a33-4d0c-83d2-d01dc58929a5 | Get-PIMAssignments eligible schedules | High; retain |
| RoleAssignmentSchedule.Read.Directory | d5fe8ce8-684c-4c83-a52c-46e882ce4be1 | Get-PIMAssignments active schedules | High; retain |
| MailboxSettings.Read | 40f97065-369a-49f4-947c-6a255697ae91 | Get-MailboxRulesGraph | High; retain |

## Exchange and directory role

Exchange resource 00000002-0000-0ff1-ce00-000000000000.

| Entry | Configured GUID | Assessment |
|---|---|---|
| Exchange.ManageAsApp | dc50a0fb-09a3-484d-be87-e023b12c6440 | High; Microsoft documents this for EXO app-only PowerShell. RBAC also required. |
| Mail.ReadWrite | e2a3a72e-5f79-4c64-b1b1-878b674786c9 | Critical if effective; this is the documented Graph role GUID. Whether Exchange exposes it is unverified. Resolve against Exchange resource appRoles; do not assume valid or remove. |
| Exchange Administrator role template | 29232cdf-9323-42fd-ade2-1d097af3e4de | Critical; broad administrative role, supported app-only model. Consider custom management roles only after complete testing. |

M.E.G. activates role if necessary and adds service principal to membership on new app setup. Existing apps skip role assignment. EXO paths: Get-MailboxAuditStatus, Get-MailboxPermissions, Get-MailboxRules, Show-MailboxRules, Get-AdminAuditLog, Get-MailboxAuditLog, Get-UAL, Get-Sessions, Get-MessageIDs, Get-TransportRules, Show-TransportRules, Get-MessageTraceLog, GUI Get-AdminAuditLogConfig. Exact underlying cmdlet RBAC and app-only compatibility remain to be verified. Graph mail collection is distinct from EXO PowerShell.

## Installer delegated Graph scopes

| Scope | Observed purpose | Risk / disposition |
|---|---|---|
| RoleManagement.ReadWrite.Directory | Activate directory role, add member | Critical; documented requirement |
| Application.ReadWrite.All | Create/update app, credentials, service principal | Critical; retain for installer |
| Directory.ReadWrite.All | Broad directory modification; no unique operation established | Critical; investigate redundancy |
| RoleManagement.ReadWrite.Exchange | Exchange RBAC administration; current role assignment uses Entra directoryRoles instead | Critical; investigate necessity |
| Organization.Read.All | Get-MgOrganization / tenant discovery | High; retain |
| AppRoleAssignment.ReadWrite.All | POST servicePrincipals/{id}/appRoleAssignments | Critical; required with supported application read permission |

Scope names resolved by Graph rather than hardcoded delegated GUIDs. Admin consent and operator directory privileges are distinct from scopes. Microsoft lists Privileged Role Administrator as least privileged supported role to grant Graph app roles. These scopes are not delegated grants to the persistent collector itself.

## Findings and proposed investigations (no changes)

- Security alerts: upstream Get-SecurityAlerts declares SecurityEvents.Read.All but uses Get-MgSecurityAlertV2 with app authentication. Microsoft documents SecurityAlert.Read.All for alerts_v2. Potential coverage gap; keep existing scope for secure score, test alerts before any permission proposal.
- Mail: upstream explicitly requests Mail.ReadWrite even though inspected requests use GET. Mail.Read may be a future candidate, but scope checks and MIME/attachment exports must pass. Mail.ReadBasic.All potentially redundant.
- Application write: separate administrative uninstall from collector identity as a future option; no implementation here.
- Licensing: upstream Get-Licenses/Get-LicensesByUser use subscribedSku and user license details; narrower LicenseAssignment.Read.All documented for SKU access. M.E.G. also maps Get-ProductLicenses, absent from inspected upstream manifest exports. Verify command availability and app-only support.
- Devices: upstream declares Application.Read.All but actual device and owner/user APIs differ; retain Device.Read.All pending tests.
- UAL: AuditLogsQuery.Read.All covers all workloads; verify known events, pagination, licensing and retention.
- OAuth and MFA: OAuth collection also reads delegated grants and app-role assignments; MFA reads registration reports. Declared scope alone is not proof of sufficient API access.
- Consent: manifest update is not a grant. Grant-AdminConsent counts POST successes or string-matched already-exists errors without full read-back; missing EXO resource can be skipped without failing. Manual fallback waits without verification. Existing apps skip grants. Set-ApiPermissions logs errors without rethrowing.
- Directory role: initial success not independently read back; membership lookup pagination not handled. Existing app may have missing or extra grants.
- Uninstall: PR #5 preserves local evidence; independently verify cloud deletion and residual assignments in disposable tenant.

## Verification plan (not executed)

Using existing authorized read access, inspect app requiredResourceAccess, service principal appRoleAssignments, each resource service principal appRoles (ID, value, enabled, allowedMemberTypes), installer oauth2PermissionGrants, and directory role memberships / unified role assignments. Follow pagination. Compare resource plus role IDs, distinguish missing/extra/wrong-resource/disabled/unverified. Record UTC timestamp, tenant/app/object IDs, never tokens or private keys. Test each command against known synthetic data, verify counts/content and error reporting. Any future changes need explicit approval, a separate disposable application, and one-change-at-a-time regression testing. Do not grant new permissions merely for this audit.

## Sources

- [Microsoft Graph permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference)
- [EXO app-only authentication and role options](https://learn.microsoft.com/en-us/powershell/exchange/app-only-auth-powershell-v2)
- [Exchange application RBAC](https://learn.microsoft.com/en-us/exchange/permissions-exo/application-rbac)
- [Grant appRoleAssignment](https://learn.microsoft.com/en-us/graph/api/serviceprincipal-post-approleassignments)
- [Activate role](https://learn.microsoft.com/en-us/graph/api/directoryrole-post-directoryroles)
- [Add role member](https://learn.microsoft.com/en-us/graph/api/directoryrole-post-members)
- [List alerts V2](https://learn.microsoft.com/en-us/graph/api/security-list-alerts_v2)
- [Subscribed SKU](https://learn.microsoft.com/en-us/graph/api/subscribedsku-get)
- [Upstream manifest](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Microsoft-Extractor-Suite.psd1)
- Upstream inspected main scripts: [Get-Emails](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-Emails.ps1), [Get-Rules](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-Rules.ps1), [Get-Roles](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-Roles.ps1), [Get-UALGraph](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-UALGraph.ps1), [Get-OAuthPermissions](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-OAuthPermissions.ps1), [Get-UsersInfo](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-UsersInfo.ps1), [Get-Groups](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-Groups.ps1), [Get-MFAStatus](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-MFAStatus.ps1), [Get-RiskyEvents](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-RiskyEvents.ps1), [Get-ConditionalAccessPolicy](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-ConditionalAccessPolicy.ps1), [Get-AzureEntraGraphLogs](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-AzureEntraGraphLogs.ps1), [Get-Devices](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-Devices.ps1), [Get-SecureScore](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-SecureScore.ps1), [Get-SecurityAlerts](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-SecurityAlerts.ps1), [Get-ProductLicenses](https://github.com/invictus-ir/Microsoft-Extractor-Suite/blob/main/Scripts/Get-ProductLicenses.ps1). Upstream is not pinned by M.E.G.; re-audit installed version.

**Limitations:** All configured entries inventoried, not exhaustive independent GUID verification or live authorization testing. EXO underlying role mapping remains open. No permission changes, no grants, no merge.
