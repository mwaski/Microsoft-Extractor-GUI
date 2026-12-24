# Automated MES compatibility testing (Phase 2.6)

The CI quality job checks out the reviewed MES source commit 4bab62ca0bc0715b8fe304d08c172eeaf49127dd separately, with credentials not persisted. It never imports MES, connects to Microsoft, or runs generated commands. No API permissions or authentication methods are added.

The scanner parses the manifest and nested module scripts, records explicit exports, parameter names/types, mandatory attributes, ValidateSet/ValidateRange and default expressions. It loads only reviewed M.E.G. preview-generation functions and literal maps, uses synthetic control values, and parses generated preview text as data. It tests all mapped commands with the global output choices and separately exercises Quick UAL and Graph resume. Findings and unexercised commands are written to test-results/MES-Compatibility.json in the existing quality artifact.

## Run locally
Obtain a reviewed MES source checkout (not a tenant or module installation), then run:

```powershell
.\tests\Invoke-MesCompatibility.ps1 -MesSource C:\src\Microsoft-Extractor-Suite
```

To compare a newer source snapshot with a saved report, use a different output path:

```powershell
.\tests\Invoke-MesCompatibility.ps1 -MesSource C:\src\MES-new -BaselinePath C:\reports\MES-old.json -ReportPath C:\reports\MES-new.json -Strict
```

Strict mode fails for findings or contract drift. CI initially generates an advisory report (scanner execution failures still fail the job) so pre-existing discrepancies can be reconciled before turning on the strict gate. Keep the reviewed commit pinned until a new snapshot is explicitly reviewed. Same manifest version does not guarantee identical source or published package.

## Limitations
This is sampled static analysis, not a full PowerShell binder, API compatibility test, or evidence completeness assessment. Some arguments are dynamic and cannot be safely evaluated; declared defaults are compared as source text, not executed. Parameter-set semantics, aliases, runtime dependencies, exact installed gallery package differences, and tenant authorizations require separate validation. A clean report is not approval for production collection. Never grant permissions to resolve a static discrepancy.
