# Quick start

## Before you begin
Use an authorized Windows test workstation and a separate Microsoft 365 commercial test tenant. Review [the permission audit](API-PERMISSIONS.md) before consenting: setup can grant broad application access and directory roles. Do not use a production tenant simply to test the tool.

## Obtain and verify the application
Download a successful Windows x64 build artifact from [Actions](https://github.com/mwaski/Microsoft-Extractor-GUI/actions) or a published release if one exists. Extract the executable and SHA256SUMS.txt into the same directory. In PowerShell:

```powershell
$expected, $file = (Get-Content .\SHA256SUMS.txt -Raw).Trim() -split '\s+', 2
if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $expected) {
    throw 'Software checksum mismatch'
}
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