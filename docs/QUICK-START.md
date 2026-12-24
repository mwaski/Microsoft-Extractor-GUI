# Quick start

## Before you begin
Use an authorized Windows test workstation and a separate Microsoft 365 commercial test tenant. Review [the permission audit](API-PERMISSIONS.md) before consenting: setup can grant broad application access and directory roles. Do not use a production tenant simply to test the tool.

## Obtain and verify the application
Download a successful Windows x64 build artifact from [Actions](https://github.com/mwaski/Microsoft-Extractor-GUI/actions) or a published release if one exists. For v0.2.0, keep the executable, LICENSE.txt, THIRD-PARTY-NOTICES.txt and SHA256SUMS.txt together in one directory. In PowerShell, verify all three payloads:

```powershell
$required = @('MEG-v0.2.0-win-x64.exe', 'LICENSE.txt', 'THIRD-PARTY-NOTICES.txt')
$seen = @()
foreach ($line in Get-Content -LiteralPath .\SHA256SUMS.txt -ErrorAction Stop) {
    if ($line -cnotmatch '^([a-f0-9]{64})  ([A-Za-z0-9.-]+)
```

This verifies software bytes against the supplied manifest, not publisher authenticity. Builds are unsigned. Do not bypass organizational application controls.

## First collection
1. Launch the executable or source script using Windows PowerShell 5.1. Install PowerShell 7 for Graph UAL where approved.
2. In M.E.G Setup, select and install required modules using approved repositories.
3. Choose Install / Setup Tenant; authenticate as an authorized administrator, verify the exact tenant ID and review the consent operations. Retain the installer log and read-back report.
4. Refresh tenants and select the intended tenant. Set an existing, accessible output directory with adequate capacity.
5. Choose collection commands and filters, including explicit date ranges where relevant. Run Health Check, optionally including cloud checks. Investigate failures and unverified results.
6. Enter optional case reference and examiner on Collection Report. Build Commands, review every generated command and validation message, then Execute.
7. Review each phase's console, output files, Collection_Summary.json and Collection_Summary.html. Check failed and unattempted commands, staging retention and upstream logs. Reconcile with expected records independently.

See the [user guide](USER-GUIDE.md) and [troubleshooting guide](TROUBLESHOOTING.md).) {
        throw 'Invalid checksum manifest'
    }
    $expected = $Matches[1]
    $file = $Matches[2]
    if ($file -cnotin $required -or $file -cin $seen) {
        throw "Unexpected or duplicate manifest entry: $file"
    }
    if ((Get-FileHash -LiteralPath $file -Algorithm SHA256 -ErrorAction Stop).Hash -ne $expected) {
        throw "Checksum mismatch: $file"
    }
    $seen += $file
}
if ($seen.Count -ne $required.Count) { throw 'Missing manifest entries' }
'All three payload checksums match.'
```

This verifies software bytes against the supplied manifest, not publisher authenticity. Builds are unsigned. Do not bypass organizational application controls.

## First collection
1. Launch the executable or source script using Windows PowerShell 5.1. Install PowerShell 7 for Graph UAL where approved.
2. In M.E.G Setup, select and install required modules using approved repositories.
3. Choose Install / Setup Tenant; authenticate as an authorized administrator, verify the exact tenant ID and review the consent operations. Retain the installer log and read-back report.
4. Refresh tenants and select the intended tenant. Set an existing, accessible output directory with adequate capacity.
5. Choose collection commands and filters, including explicit date ranges where relevant. Run Health Check, optionally including cloud checks. Investigate failures and unverified results.
6. Enter optional case reference and examiner on Collection Report. Build Commands, review every generated command and validation message, then Execute.
7. Review each phase's console, output files, Collection_Summary.json and Collection_Summary.html. Check failed and unattempted commands, staging retention and upstream logs. Reconcile with expected records independently.

See the [user guide](USER-GUIDE.md) and [troubleshooting guide](TROUBLESHOOTING.md).