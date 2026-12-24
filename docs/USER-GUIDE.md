# User guide

## Tenant setup and storage
M.E.G. manages tenant configuration beneath C:\Microsoft_Extractor_GUI by default, or the supplied -ConfigRoot. Select a tenant using the dropdown; Refresh reloads configurations. App IDs, tenant IDs and thumbprints identify the configured app and certificate; they do not prove a live session identity. Protect configuration, private keys and output with organizational access controls.

Install / Setup Tenant launches the embedded installer in a separate PowerShell process. Setup can create an app, certificate and grants. Review [permissions](API-PERMISSIONS.md) and [security](SECURITY-REVIEW.md) first. Use -NewCert only for an approved certificate replacement and follow explicit confirmation prompts. Uninstall Tenant is a cloud app deletion operation, not local evidence cleanup. Review its identity and confirmation; local config and evidence are retained.

## Command builder
Select Graph or Exchange collection categories. Select Standard deliberately excludes some targeted and costly commands; it is not a complete collection preset. Set user IDs, output, encoding and other supported global and per-command flags. Prerequisite warnings can cause selected commands to be omitted. Graph UAL supports explicit start/end dates, last N days or pull-all (365-day requested range); pull-all takes precedence. Quick UAL triage replaces the previous Graph triage mode and uses the existing Exchange Online certificate session. It searches the selected date window for the built-in operations preset or custom operations, with a hard limit of 5,000 results per operation. It is not exhaustive: review upstream logs for truncation and errors, and use full UAL for evidence acquisition. Graph-only IP, service, keyword, record-type and object-ID filters are rejected in Quick UAL rather than silently ignored. Quick UAL accepts CSV, JSON or SOF-ELK combined output; the upstream function also writes individual CSV and JSON files. For Graph UAL, the default split-file threshold is 250,000 events per file, not a total acquisition limit. Review actual generated commands and upstream licensing/retention constraints.

Build Commands creates the preview; rebuild after changing filters, selections or identity. Execute runs the last generated commands in separate Graph/Exchange windows when both are present. A changed tenant, application, certificate, domain or output requires rebuilding. Graph prefers PowerShell 7 when discovered; Exchange uses Windows PowerShell. Review both windows independently.

## Readiness
Health Check is advisory. Local checks cover configuration, certificate, module discovery and destination; optional cloud checks use configured certificate authentication and read-only queries. UNVERIFIED is not PASS. Module discovery is not import or compatibility proof. See [health checks](HEALTH-CHECK.md). Test UAL Status separately queries Exchange audit ingestion configuration; enabled ingestion does not prove all desired logs exist.

## Reports and output
Collection Report accepts optional case and examiner metadata. Each phase creates HTML and JSON reports if execution reaches finalization and output is writable. Reports include requested command text, observed outcomes, UTC times, loaded modules and output statistics. Outputs can contain sensitive case identifiers; protect and share only as authorized. A phase without reported errors is not proof of complete acquisition. See [report semantics](COLLECTION-REPORTING.md).

Existing evidence organization is retained. Transfer failures can leave staging files; do not delete them without reconciliation. Abrupt termination or setup failure can prevent reports. Evidence hashing is not implemented.

## Setup and About
M.E.G Setup manages modules; inspect proposed actions and confirm removals. Use approved sources and check compatibility before updates. About shows the version, project attribution and limitations. For software support, report reproducible issues without tenant data, tokens, private keys or evidence.