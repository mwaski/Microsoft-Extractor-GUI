param(
    [switch]$NewCert,
    [switch]$Help,
    [switch]$ShowConsole,
    [string]$ConfigRoot = "C:\Microsoft_Extractor_GUI"
)

# ----------------------------------------
# Help
# ----------------------------------------
$script:MegVersion = '0.2.2'

if ($Help) {
    Write-Host "============================================================"
    Write-Host "Microsoft Extractor GUI v$script:MegVersion - Help"
    Write-Host "============================================================"
    Write-Host ""
    Write-Host "USAGE:"
    Write-Host "  .\Microsoft_Extractor_GUI.ps1                  # Launch the GUI (Commercial cloud)"
    Write-Host "  .\Microsoft_Extractor_GUI.ps1 -NewCert         # Replace existing certificates with new one"
    Write-Host "  .\Microsoft_Extractor_GUI.ps1 -ShowConsole     # Keep the console window visible behind the GUI"
    Write-Host "  .\Microsoft_Extractor_GUI.ps1 -Help            # Show this help message"
    Write-Host ""
    Write-Host "PARAMETERS:"
    Write-Host "  -NewCert           Replaces any existing certificates with a new certificate"
    Write-Host "                     Use this option when you want to rotate the certificate on an"
    Write-Host "                     existing application. Admin consent is not re-requested if the"
    Write-Host "                     application already existed."
    Write-Host ""
    Write-Host "  -ShowConsole       Keeps the console window visible behind the GUI"
    Write-Host ""
    Write-Host "  -ConfigRoot        Root folder for tenant configs and output (default C:\Microsoft_Extractor_GUI)"
    Write-Host ""
    Write-Host "  -Help              Shows this help message and exits"
    Write-Host ""
    exit
}

# ----------------------------------------
# Hide our console window (GUI app)
# ----------------------------------------
# Only hides when this process owns the console (launched via double-click /
# "Run with PowerShell"). When started from an existing terminal, more than one
# process is attached to the console, so it stays visible for development.
# -ShowConsole forces it to stay visible either way.
if (-not $ShowConsole) {
    try {
        Add-Type -Namespace Win32 -Name ConsoleUtil -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")]  public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
[DllImport("kernel32.dll")] public static extern uint GetConsoleProcessList(uint[] processList, uint processCount);
'@
        $consoleWindow = [Win32.ConsoleUtil]::GetConsoleWindow()
        $attachedProcs = [Win32.ConsoleUtil]::GetConsoleProcessList((New-Object uint32[] 2), 2)
        if ($consoleWindow -ne [IntPtr]::Zero -and $attachedProcs -le 1) {
            [void][Win32.ConsoleUtil]::ShowWindow($consoleWindow, 0)   # 0 = SW_HIDE
        }
    }
    catch { Write-Warning "Could not hide console: $($_.Exception.Message)" }
}

# ----------------------------------------
# Embedded standalone installer (single source of truth).
# When the Install / Setup Tenant button is clicked, this text is written
# to a temp .ps1 and launched in a new powershell.exe window with
# -ConfigRoot (and -NewCert when applicable) passed through.
# ----------------------------------------
$installerScriptText = @'
param(
    [switch]$NewCert,
    [switch]$Help,
    [string]$ConfigRoot = "C:\Microsoft_Extractor_GUI"
)

# ----------------------------------------
# Help
# ----------------------------------------
if ($Help) {
    Write-Host "============================================================"
    Write-Host "M365 App Install Script - Help"
    Write-Host "============================================================"
    Write-Host ""
    Write-Host "USAGE:"
    Write-Host "  .\M365_App_Install.ps1                         # Normal operation (Commercial cloud)"
    Write-Host "  .\M365_App_Install.ps1 -NewCert                # Replace existing certificates with new one"
    Write-Host "  .\M365_App_Install.ps1 -Help                   # Show this help message"
    Write-Host ""
    Write-Host "PARAMETERS:"
    Write-Host "  -NewCert           Replaces any existing certificates with a new certificate"
    Write-Host "                     Use this option when you want to rotate the certificate on an"
    Write-Host "                     existing application. Admin consent is not re-requested if the"
    Write-Host "                     application already existed."
    Write-Host ""
    Write-Host "  -Help              Shows this help message and exits"
    Write-Host ""
    exit
}

# ----------------------------------------
# Script Version / Header
# ----------------------------------------
$ScriptVersion = "0.2.2"

Write-Host "============================================================"
Write-Host "M365 App Install Script - Version $ScriptVersion"
if ($NewCert) {
    Write-Host "Running with -NewCert: Will replace existing certificates on existing apps"
}
Write-Host "Cloud Environment: Commercial (graph.microsoft.com)"
Write-Host "============================================================"

Write-Host -ForegroundColor DarkMagenta "Script Version: $ScriptVersion"

# ----------------------------------------
# Cloud Endpoints (Commercial Only)
# ----------------------------------------
$GraphEndpoint = "https://graph.microsoft.com"
$LoginEndpoint = "https://login.microsoftonline.com"
$ExchangeEnvironment = "O365Default"

Write-Host "Graph Endpoint: $GraphEndpoint"
Write-Host "Login Endpoint: $LoginEndpoint"
Write-Host "Exchange Environment: $ExchangeEnvironment"


Write-Host ""  # Add blank line for readability

# ----------------------------------------
# Module Import (Microsoft Graph)
# ----------------------------------------
try {
    Get-Module Microsoft.Graph* | Remove-Module -Force -ErrorAction SilentlyContinue

    Import-Module Microsoft.Graph.Authentication -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Applications -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Users -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.DirectoryObjects -Force -ErrorAction Stop
}
catch {
    Write-Host "Failed to import Microsoft Graph modules: $($_.Exception.Message)"
    Write-Host "Attempting to uninstall and reinstall Microsoft Graph modules..."

    try {
        Write-Host "Uninstalling existing Microsoft Graph modules..."
        Uninstall-Module Microsoft.Graph -AllVersions -Force -ErrorAction SilentlyContinue

        Write-Host "Installing latest Microsoft Graph module..."
        Install-Module Microsoft.Graph -Scope CurrentUser -Force -AllowClobber

        Write-Host "Re-importing modules..."
        Import-Module Microsoft.Graph.Authentication -Force -ErrorAction Stop
        Import-Module Microsoft.Graph.Applications -Force -ErrorAction Stop
        Import-Module Microsoft.Graph.Users -Force -ErrorAction Stop
        Import-Module Microsoft.Graph.DirectoryObjects -Force -ErrorAction Stop

        Write-Host "Microsoft Graph modules reinstalled and imported successfully."
    }
    catch {
        Write-Host "Failed to reinstall Microsoft Graph modules: $($_.Exception.Message)"
        Write-Host "Please manually run the following commands as Administrator:"
        Write-Host "Uninstall-Module Microsoft.Graph -AllVersions -Force"
        Write-Host "Install-Module Microsoft.Graph -Scope CurrentUser -Force"
        exit
    }
}

# ----------------------------------------
# Logging Helpers
# ----------------------------------------
$baseOutputDir = $ConfigRoot

Function Protect-MegLogText {
    param([string]$Message)
    if ([string]::IsNullOrEmpty($Message)) { return '' }
    if ($Message -match '(?i)(?:\bauthorization\s*[:=]|\bbearer\s+\S|\b(?:access[_ -]?token|refresh[_ -]?token|id[_ -]?token|client[_ -]?secret|client[_ -]?assertion|password|proof)\s*["'']?\s*[:=]|-----BEGIN (?:[A-Z0-9]+ )*PRIVATE KEY-----|eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+)') {
        return '[REDACTED: credential-bearing diagnostic]'
    }
    return ($Message -replace '[\x00-\x1F\x7F\u0085\u2028\u2029]', ' ')
}

Function Write-Log {
    param (
        [string]$Message,
        [string]$Level = "INFO"
    )

    $timestamp = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    $logEntry = "$timestamp [$Level] $(Protect-MegLogText $Message)"

    switch ($Level) {
        "INFO" { Write-Host $logEntry -ForegroundColor Green }
        "WARNING" { Write-Host $logEntry -ForegroundColor Yellow }
        "ERROR" { Write-Host $logEntry -ForegroundColor Red }
        default { Write-Host $logEntry -ForegroundColor White }
    }

    if ($Level -eq "ERROR") {
        if (-not [string]::IsNullOrEmpty($errorLogPath)) {
            try {
                $errorLogDir = Split-Path $errorLogPath -Parent
                if (-not (Test-Path $errorLogDir)) {
                    New-Item -ItemType Directory -Path $errorLogDir -Force -ErrorAction Stop | Out-Null
                }
                if (-not (Test-Path $errorLogPath)) {
                    New-Item -ItemType File -Path $errorLogPath -Force -ErrorAction Stop | Out-Null
                }
                Add-Content -LiteralPath $errorLogPath -Value $logEntry -Encoding UTF8 -ErrorAction Stop
            }
            catch {
                Write-Host "[WARNING] Could not write to error log file: $($_.Exception.Message)" -ForegroundColor Yellow
            }
        }
    }
    else {
        if (-not [string]::IsNullOrEmpty($logFilePath)) {
            try {
                $logDir = Split-Path $logFilePath -Parent
                if (-not (Test-Path $logDir)) {
                    New-Item -ItemType Directory -Path $logDir -Force -ErrorAction Stop | Out-Null
                }
                if (-not (Test-Path $logFilePath)) {
                    New-Item -ItemType File -Path $logFilePath -Force -ErrorAction Stop | Out-Null
                }
                Add-Content -LiteralPath $logFilePath -Value $logEntry -Encoding UTF8 -ErrorAction Stop
            }
            catch {
                Write-Host "[WARNING] Could not write to log file: $($_.Exception.Message)" -ForegroundColor Yellow
            }
        }
    }
}

Function Initialize-OutputDirectory {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Low')]
    param ([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        if ($PSCmdlet.ShouldProcess($Path, 'Create output directory')) {
            New-Item -ItemType Directory -Path $Path -Force | Out-Null
        }
    }
}

Function Invoke-RetryOperation {
    param (
        [scriptblock]$Operation,
        [int]$MaxRetries = 3,
        [int]$RetryDelaySeconds = 5
    )

    for ($i = 1; $i -le $MaxRetries; $i++) {
        try {
            & $Operation
            return $true
        }
        catch {
            Write-Log "Attempt $i failed: $($_.Exception.Message)" -Level "WARNING"
            if ($i -lt $MaxRetries) {
                Write-Log "Retrying in $RetryDelaySeconds seconds..."
                Start-Sleep -Seconds $RetryDelaySeconds
            }
            else {
                Write-Log "All retry attempts failed." -Level "ERROR"
                throw
            }
        }
    }
}

# ----------------------------------------
# Connect to Microsoft Graph (Interactive)
# ----------------------------------------
Write-Host "Connecting to Microsoft Graph ($GraphEndpoint)..."
try {
    Connect-MgGraph -Scopes "RoleManagement.ReadWrite.Directory", "Application.ReadWrite.All", "Directory.ReadWrite.All", "RoleManagement.ReadWrite.Exchange", "Organization.Read.All", "AppRoleAssignment.ReadWrite.All" -NoWelcome -ErrorAction Stop
    Write-Host "Successfully connected to Microsoft Graph."
}
catch {
    Write-Host "Failed to connect to Microsoft Graph: $($_.Exception.Message)"
    Write-Host "Please ensure you have the necessary permissions and try again."
    exit
}

# ----------------------------------------
# Tenant / Domain Discovery
# ----------------------------------------
$appName = "Microsoft Extractor GUI"
$redirectUri = "https://www.google.com"

Write-Host "Retrieving the Tenant ID and Primary Domain..."
try {
    $context = Get-MgContext
    if (-not $context) {
        throw "Not authenticated to Microsoft Graph. Please run Connect-MgGraph first."
    }

    Write-Host "Connected to tenant: $($context.TenantId)"
    Write-Host "Account: $($context.Account)"

    $tenantId = $null
    $PrimaryDomain = $null

    try {
        Write-Log "Trying Method 1: Get-MgOrganization..." -Level "INFO"
        $tenant = Get-MgOrganization -ErrorAction Stop
        if ($tenant -and $tenant.Count -gt 0) {
            $tenantId = $tenant[0].Id
            Write-Log "Successfully retrieved tenant ID via Get-MgOrganization: $tenantId" -Level "INFO"
        }
    }
    catch {
        Write-Log "Method 1 failed: $($_.Exception.Message)" -Level "WARNING"
    }

    if (-not $tenantId) {
        Write-Log "Trying Method 2: Using context TenantId..." -Level "INFO"
        $tenantId = $context.TenantId
        if ($tenantId) {
            Write-Log "Using tenant ID from context: $tenantId" -Level "INFO"
        }
    }

    try {
        Write-Host "Trying to get domain information using Graph API..."
        $domainsResult = Invoke-MgGraphRequest -Method GET -Uri "$GraphEndpoint/v1.0/domains"

        if ($domainsResult.value -and $domainsResult.value.Count -gt 0) {
            $defaultDomain = $domainsResult.value | Where-Object { $_.isDefault -eq $true }
            if ($defaultDomain) {
                $PrimaryDomain = $defaultDomain.id
                Write-Host "Primary Domain (default): $PrimaryDomain"
            }
            else {
                $verifiedDomain = $domainsResult.value | Where-Object { $_.isVerified -eq $true } | Select-Object -First 1
                if ($verifiedDomain) {
                    $PrimaryDomain = $verifiedDomain.id
                    Write-Host "Using first verified domain: $PrimaryDomain"
                }
                else {
                    $PrimaryDomain = $domainsResult.value[0].id
                    Write-Host "Using first available domain: $PrimaryDomain"
                }
            }
        }
        else {
            Write-Host "No domains found in tenant"
            $PrimaryDomain = $null
        }
    }
    catch {
        Write-Host "Failed to retrieve domain information via Graph API: $($_.Exception.Message)"
        $PrimaryDomain = $null
    }

    if (-not $tenantId) {
        throw "Could not retrieve tenant ID using any method"
    }

    if (-not $PrimaryDomain) {
        Write-Host "Could not retrieve domain information. Using tenant ID as domain name..."
        $PrimaryDomain = $tenantId
        Write-Host "Using Tenant ID as domain: $PrimaryDomain"
    }

    if ($tenantId -ne $context.TenantId) { throw "Discovered tenant does not match authenticated tenant." }
    Write-Host "Final Tenant ID: $tenantId"
    Write-Host "Final Primary Domain: $PrimaryDomain"
    $confirmation = Read-Host "Type the tenant ID shown above to authorize provisioning in this tenant"
    if ($confirmation -ne $tenantId) { throw "Tenant confirmation did not match; provisioning cancelled." }
}
catch {
    Write-Host "Failed to retrieve tenant information: $($_.Exception.Message)"
    Write-Host "Error details: $($_.Exception.InnerException.Message)"
    Write-Host ""
    Write-Host "Troubleshooting suggestions:"
    Write-Host "1. Ensure you have the required permissions (Organization.Read.All)"
    Write-Host "2. Check if Conditional Access policies are blocking the connection"
    Write-Host "3. Verify MFA requirements are satisfied"
    Write-Host "4. Try running: Connect-MgGraph -Scopes 'Organization.Read.All' -Force"
    exit
}

# ----------------------------------------
# Initialize Output / Logging Paths
# ----------------------------------------
$orgFolderName = $PrimaryDomain -replace '[\\/:*?"<>|]', '_'
$outputDir = Join-Path -Path $baseOutputDir -ChildPath $orgFolderName
$configDir = Join-Path -Path $outputDir -ChildPath "Config"

@($outputDir, $configDir) | ForEach-Object {
    Initialize-OutputDirectory -Path $_
}

$logFilePath = Join-Path -Path $outputDir -ChildPath "log.txt"
$errorLogPath = Join-Path -Path $outputDir -ChildPath "error_log.txt"

foreach ($file in @($logFilePath, $errorLogPath)) {
    if (-not (Test-Path -Path $file)) {
        New-Item -Path $file -ItemType File -Force | Out-Null
    }
}

Write-Log "Logging initialized. Output directory: $configDir" -Level "INFO"
Write-Log "All output files will be stored in: $configDir" -Level "INFO"

$ErrorActionPreference = "Continue"
$global:Error.Clear()

# ----------------------------------------
# API Permissions Helper
# ----------------------------------------
# Application permission IDs (Graph + Exchange Online).
# Used both for the requiredResourceAccess manifest and for programmatic admin consent.
$script:graphResourceAppId    = "00000003-0000-0000-c000-000000000000"
$script:exchangeResourceAppId = "00000002-0000-0ff1-ce00-000000000000"

$script:graphPermissions = @(
    @{ id = "1bfefb4e-e0b5-418b-a88f-73c46d2cc8e9"; type = "Role" }, # Application.ReadWrite.All
    @{ id = "9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30"; type = "Role" }, # Application.Read.All
    @{ id = "b0afded3-3588-46d8-8b3d-9842eff778da"; type = "Role" }, # AuditLog.Read.All
    @{ id = "5e1e9171-754d-478c-812c-f1755a9a4c2d"; type = "Role" }, # AuditLogsQuery.Read.All
    @{ id = "7ab1d382-f21e-4acd-a863-ba3e13f7da61"; type = "Role" }, # Directory.Read.All
    @{ id = "6e472fd1-ad78-48da-a0f0-97ab2c6b769e"; type = "Role" }, # IdentityRiskEvent.Read.All
    @{ id = "dc5007c0-2d7d-4c42-879c-2dab87571379"; type = "Role" }, # IdentityRiskyUser.Read.All
    @{ id = "693c5e45-0940-467d-9b8a-1022fb9d42ef"; type = "Role" }, # Mail.ReadBasic.All
    @{ id = "246dd0d5-5bd0-4def-940b-0421030a5b68"; type = "Role" }, # Policy.Read.All
    @{ id = "38d9df27-64da-44fd-b7c5-a6fbac20248f"; type = "Role" }, # UserAuthenticationMethod.Read.All
    @{ id = "df021288-bdef-4463-88db-98f22de89214"; type = "Role" }, # User.Read.All
    @{ id = "5b567255-7703-4780-807c-7be8301ae99b"; type = "Role" }, # Group.Read.All
    @{ id = "7438b122-aefc-4978-80ed-43db9fcc7715"; type = "Role" }, # Device.Read.All
    @{ id = "e2a3a72e-5f79-4c64-b1b1-878b674786c9"; type = "Role" }, # Mail.ReadWrite
    @{ id = "483bed4a-2ad3-4361-a73b-c83ccdbdc53c"; type = "Role" }, # RoleManagement.Read.Directory
    @{ id = "bf394140-e372-4bf9-a898-299cfc7564e5"; type = "Role" }, # SecurityEvents.Read.All
    @{ id = "ff278e11-4a33-4d0c-83d2-d01dc58929a5"; type = "Role" }, # RoleEligibilitySchedule.Read.Directory
    @{ id = "d5fe8ce8-684c-4c83-a52c-46e882ce4be1"; type = "Role" }, # RoleAssignmentSchedule.Read.Directory
    @{ id = "40f97065-369a-49f4-947c-6a255697ae91"; type = "Role" }  # MailboxSettings.Read
)

$script:exchangePermissions = @(
    @{ id = "dc50a0fb-09a3-484d-be87-e023b12c6440"; type = "Role" }, # Exchange.ManageAsApp
    @{ id = "e2a3a72e-5f79-4c64-b1b1-878b674786c9"; type = "Role" }  # Mail.ReadWrite
)


# Independent read-back: GET only, never repairs or grants permissions.
Function Get-MegGraphPage {
    param([string]$Uri, [string]$Endpoint, [scriptblock]$ReadRequest)
    $base = [uri]$Endpoint
    $seen = @{}
    while ($Uri) {
        $target = [uri]$Uri
        if (-not $target.IsAbsoluteUri -or $target.Scheme -ne 'https' -or $target.Authority -ne $base.Authority -or $target.UserInfo -or $target.Fragment) {
            throw 'Unexpected Graph pagination URL.'
        }
        if ($seen.ContainsKey($Uri) -or $seen.Count -ge 10000) { throw 'Graph pagination did not complete safely.' }
        $seen[$Uri] = $true
        $page = & $ReadRequest $Uri
        if ($null -eq $page -or $null -eq $page.value) { throw 'Graph collection response missing value.' }
        foreach ($item in $page.value) { $item }
        $Uri = $page.'@odata.nextLink'
    }
}

Function Test-MegPermissionReadback {
    param(
        [guid]$TenantId,
        [guid]$ApplicationId,
        [guid]$ApplicationObjectId,
        [guid]$ServicePrincipalId,
        [string]$Endpoint,
        [object[]]$Resources,
        [scriptblock]$ReadRequest = { param($Uri) Invoke-MgGraphRequest -Method GET -Uri $Uri -ErrorAction Stop },
        [scriptblock]$ReadContext = { Get-MgContext -ErrorAction Stop }
    )
    $rows = New-Object 'System.Collections.Generic.List[object]'
    $roleStatus = 'Unverified'
    $roleTemplate = '29232cdf-9323-42fd-ade2-1d097af3e4de'
    $identityOK = $false
    $note = ''
    try {
        $context = & $ReadContext
        if (-not $context -or $context.TenantId -ne $TenantId.ToString()) { throw 'Authenticated tenant mismatch.' }
        $app = & $ReadRequest "$Endpoint/v1.0/applications/$ApplicationObjectId"
        $sp = & $ReadRequest "$Endpoint/v1.0/servicePrincipals/$ServicePrincipalId"
        if ($app.id -ne $ApplicationObjectId.ToString() -or $app.appId -ne $ApplicationId.ToString() -or
            $sp.id -ne $ServicePrincipalId.ToString() -or $sp.appId -ne $ApplicationId.ToString()) { throw 'Application or service principal identity mismatch.' }
        if ($null -eq $app.requiredResourceAccess) { throw 'Application manifest was not returned.' }
        $identityOK = $true
    }
    catch { $note = 'Identity or manifest read failed; verification unavailable.' }

    $assignmentsOK = $false
    $assignments = @()
    if ($identityOK) {
        try {
            $assignments = @(Get-MegGraphPage -Uri "$Endpoint/v1.0/servicePrincipals/$ServicePrincipalId/appRoleAssignments" -Endpoint $Endpoint -ReadRequest $ReadRequest)
            if (@($assignments | Where-Object { $_.principalId -ne $ServicePrincipalId.ToString() -or -not $_.resourceId -or -not $_.appRoleId }).Count) { throw 'Unexpected assignment response.' }
            $assignmentsOK = $true
        }
        catch { $note = 'Application role assignment read incomplete; consent unverified.' }
    }

    $expectedKeys = @{}
    $resolvedIds = @{}
    foreach ($resource in $Resources) {
        $resourceOK = $false
        $resourceSp = $null
        if ($identityOK) {
            try {
                $found = @(Get-MegGraphPage -Uri "$Endpoint/v1.0/servicePrincipals?%24filter=appId%20eq%20%27$($resource.AppId)%27&%24select=id,appId,appRoles" -Endpoint $Endpoint -ReadRequest $ReadRequest)
                if ($found.Count -ne 1 -or $found[0].appId -ne $resource.AppId -or -not $found[0].id -or $null -eq $found[0].appRoles) { throw 'Resource identity or roles unavailable.' }
                $resourceSp = $found[0]
                $resolvedIds[$resourceSp.id] = $resource.Label
                $resourceOK = $true
            }
            catch { Write-Verbose "Resource read unavailable: $($resource.Label)" }
        }
        foreach ($permission in $resource.Permissions) {
            $id = [string]$permission.id
            $manifest = 'Unverified'
            $definition = 'Unverified'
            $consent = 'Unverified'
            $name = $id
            if ($identityOK) {
                $declared = @($app.requiredResourceAccess | Where-Object { $_.resourceAppId -eq $resource.AppId } | ForEach-Object { $_.resourceAccess } | Where-Object { $_.id -eq $id -and $_.type -eq 'Role' })
                $manifest = if ($declared.Count) { 'Present' } else { 'Missing' }
            }
            if ($resourceOK) {
                $key = "$($resourceSp.id)/$id"
                $expectedKeys[$key] = $true
                $defs = @($resourceSp.appRoles | Where-Object { $_.id -eq $id })
                if ($defs.Count -eq 1) {
                    $name = $defs[0].value
                    $definition = if ($defs[0].isEnabled -eq $true -and $defs[0].allowedMemberTypes -contains 'Application') { 'Valid' } else { 'DisabledOrWrongType' }
                } else { $definition = 'NotFoundOrAmbiguous' }
                if ($assignmentsOK) {
                    $grants = @($assignments | Where-Object { $_.resourceId -eq $resourceSp.id -and $_.appRoleId -eq $id })
                    $consent = if ($grants.Count) { 'Granted' } else { 'Missing' }
                }
            }
            $rows.Add([pscustomobject]@{ Resource = $resource.Label; RoleId = $id; Name = $name; Manifest = $manifest; Definition = $definition; Consent = $consent })
        }
    }
    $extra = @()
    if ($assignmentsOK) {
        $extra = @($assignments | Where-Object { $resolvedIds.ContainsKey($_.resourceId) -and -not $expectedKeys.ContainsKey("$($_.resourceId)/$($_.appRoleId)") } | ForEach-Object { [pscustomobject]@{ resourceId = [string]$_.resourceId; appRoleId = [string]$_.appRoleId } })
    }
    if ($identityOK) {
        try {
            $roles = @(Get-MegGraphPage -Uri "$Endpoint/v1.0/directoryRoles?%24filter=roleTemplateId%20eq%20%27$roleTemplate%27" -Endpoint $Endpoint -ReadRequest $ReadRequest)
            if ($roles.Count -eq 0) { $roleStatus = 'Missing' }
            elseif ($roles.Count -eq 1 -and $roles[0].roleTemplateId -eq $roleTemplate -and $roles[0].id) {
                $members = @(Get-MegGraphPage -Uri "$Endpoint/v1.0/directoryRoles/$($roles[0].id)/members" -Endpoint $Endpoint -ReadRequest $ReadRequest)
                $roleStatus = if (@($members | Where-Object { $_.id -eq $ServicePrincipalId.ToString() }).Count) { 'Assigned' } else { 'Missing' }
            }
        }
        catch { $roleStatus = 'Unverified' }
    }
    $verified = @($rows | Where-Object { $_.Manifest -eq 'Present' -and $_.Definition -eq 'Valid' -and $_.Consent -eq 'Granted' }).Count
    [pscustomobject]@{
        CheckedUtc = [datetime]::UtcNow.ToString('o'); TenantId = $TenantId.ToString(); ApplicationId = $ApplicationId.ToString()
        ServicePrincipalId = $ServicePrincipalId.ToString(); IdentityVerified = $identityOK; AssignmentReadComplete = $assignmentsOK
        Expected = $rows.Count; Verified = $verified; Permissions = @($rows.ToArray()); ExtraAssignments = $extra
        ExchangeAdministrator = $roleStatus; Note = $note
        Status = if ($identityOK -and $assignmentsOK -and $rows.Count -gt 0 -and $verified -eq $rows.Count -and $roleStatus -eq 'Assigned') { 'Verified' } else { 'NotVerified' }
    }
}

Function Set-ApiPermissions {
    param (
        [string]$AppId
    )

    Write-Log "Assigning API permissions to the application..."

    $apiPermissionsBody = @{
        requiredResourceAccess = @(
            @{
                resourceAppId  = $script:graphResourceAppId;
                resourceAccess = $script:graphPermissions
            },
            @{
                resourceAppId  = $script:exchangeResourceAppId;
                resourceAccess = $script:exchangePermissions
            }
        )
    } | ConvertTo-Json -Depth 10

    try {
        Invoke-MgGraphRequest -Method PATCH `
            -Uri "$GraphEndpoint/v1.0/applications/$AppId" `
            -Body $apiPermissionsBody `
            -ContentType "application/json"

        Write-Log "API permissions assigned successfully."
    }
    catch {
        Write-Log "Failed to assign API permissions or update notes: $($_.Exception.Message)" -Level "ERROR"
    }
}

Function Grant-AdminConsent {
    param (
        [string]$ServicePrincipalId
    )

    Write-Log "Attempting to grant admin consent programmatically (no browser handoff)..."

    try {
        $graphLookup = Invoke-MgGraphRequest -Method GET `
            -Uri "$GraphEndpoint/v1.0/servicePrincipals?`$filter=appId eq '$($script:graphResourceAppId)'"
        if (-not $graphLookup.value -or $graphLookup.value.Count -eq 0) {
            Write-Log "Microsoft Graph service principal not found in tenant." -Level "ERROR"
            return $false
        }
        $graphResourceSpId = $graphLookup.value[0].id

        $exoLookup = Invoke-MgGraphRequest -Method GET `
            -Uri "$GraphEndpoint/v1.0/servicePrincipals?`$filter=appId eq '$($script:exchangeResourceAppId)'"
        $exoResourceSpId = if ($exoLookup.value -and $exoLookup.value.Count -gt 0) {
            $exoLookup.value[0].id
        } else {
            Write-Log "Exchange Online service principal not found in tenant - skipping Exchange grants." -Level "WARNING"
            $null
        }
    }
    catch {
        Write-Log "Resource service principal lookup failed: $($_.Exception.Message)" -Level "ERROR"
        return $false
    }

    $granted = 0
    $skipped = 0
    $failed  = 0

    $assignmentTargets = @()
    foreach ($perm in $script:graphPermissions) {
        $assignmentTargets += [pscustomobject]@{ ResourceSpId = $graphResourceSpId; AppRoleId = $perm.id; ResourceLabel = 'Graph' }
    }
    if ($exoResourceSpId) {
        foreach ($perm in $script:exchangePermissions) {
            $assignmentTargets += [pscustomobject]@{ ResourceSpId = $exoResourceSpId; AppRoleId = $perm.id; ResourceLabel = 'Exchange' }
        }
    }

    foreach ($target in $assignmentTargets) {
        $body = @{
            principalId = $ServicePrincipalId
            resourceId  = $target.ResourceSpId
            appRoleId   = $target.AppRoleId
        } | ConvertTo-Json

        try {
            Invoke-MgGraphRequest -Method POST `
                -Uri "$GraphEndpoint/v1.0/servicePrincipals/$ServicePrincipalId/appRoleAssignments" `
                -Body $body -ContentType "application/json" | Out-Null
            $granted++
        }
        catch {
            $msg = $_.Exception.Message
            $detail = if ($_.ErrorDetails) { $_.ErrorDetails.Message } else { '' }
            if ($msg -like '*already exists*' -or $detail -like '*Permission being assigned already exists*' -or $detail -like '*already exists*') {
                $skipped++
            }
            else {
                $failed++
                $errCode = ''
                if ($detail) {
                    try { $errCode = ($detail | ConvertFrom-Json -ErrorAction Stop).error.code } catch { Write-Log "Graph error detail was not valid JSON; retaining original error message." -Level "WARNING" }
                }
                $codeSuffix = if ($errCode) { " [$errCode]" } else { '' }
                Write-Log "Failed to grant $($target.ResourceLabel) appRole $($target.AppRoleId)$codeSuffix : $msg" -Level "WARNING"
                if ($detail) { Write-Log "Raw Graph response omitted for credential protection." -Level "WARNING" }
            }
        }
    }

    Write-Log "Programmatic consent result: granted=$granted, already-present=$skipped, failed=$failed" -Level "INFO"
    return ($failed -eq 0)
}

Write-Log "Starting the application setup process..." -Level "INFO"

# ----------------------------------------
# Application Lookup / Creation
# ----------------------------------------
Function Get-ApplicationObjectId {
    param (
        [string]$ApplicationId
    )

    try {
        $filter = "`$filter=appId eq '$ApplicationId'"
        $appResult = Invoke-MgGraphRequest -Method GET -Uri "$GraphEndpoint/v1.0/applications?$filter"

        if ($appResult.value -and $appResult.value.Count -gt 0) {
            return $appResult.value[0].id
        }
        else {
            Write-Host "[ERROR] Application with AppId $ApplicationId not found!" -ForegroundColor Red
            return $null
        }
    }
    catch {
        Write-Host "[ERROR] Failed to retrieve application: $($_.Exception.Message)" -ForegroundColor Red
        return $null
    }
}

Write-Log "Checking if the application already exists..." -Level "INFO"
$appCreatedInThisSession = $false

Function New-M365Application {
    try {
        $appBody = @{
            displayName    = $appName
            signInAudience = "AzureADMyOrg"
            web            = @{
                redirectUris = @($redirectUri)
            }
        } | ConvertTo-Json -Depth 10

        $newApp = Invoke-MgGraphRequest -Method POST `
            -Uri "$GraphEndpoint/v1.0/applications" `
            -Body $appBody `
            -ContentType "application/json"

        if ($null -ne $newApp -and -not [string]::IsNullOrEmpty($newApp.id)) {
            Write-Log "Application registered successfully!"
            Write-Log "App Name: $($newApp.displayName)"
            Write-Log "App ID: $($newApp.appId)"
            return $newApp
        }
        else {
            Write-Log "Application creation failed! No App ID returned." -Level "ERROR"
            exit
        }
    }
    catch {
        Write-Log "Failed to register application! Error: $($_.Exception.Message)" -Level "ERROR"

        if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
            Write-Log "Raw Graph response omitted for credential protection." -Level "ERROR"

            try {
                $parsedError = $_.ErrorDetails.Message | ConvertFrom-Json
                Write-Log "Parsed Graph API Error Message: $($parsedError.error.message)" -Level "ERROR"
            }
            catch {
                Write-Log "Failed to parse ErrorDetails.Message as JSON." -Level "ERROR"
            }
        }
        else {
            Write-Log "No ErrorDetails available in exception." -Level "ERROR"
        }

        Write-Log "Script Stack Trace: $($_.ScriptStackTrace)" -Level "ERROR"
        exit
    }
}

try {
    Write-Log "Searching for existing application using Graph API..."
    $filter = "`$filter=displayName eq '$appName'"
    $existingApps = Invoke-MgGraphRequest -Method GET -Uri "$GraphEndpoint/v1.0/applications?$filter" -ErrorAction Stop

    if ($existingApps.value -and $existingApps.value.Count -gt 0) {
        $appDetails = $existingApps.value[0]
        Write-Log "Application already exists: $($appDetails.displayName) (App ID: $($appDetails.appId))"
        $appCreatedInThisSession = $false
    }
    else {
        Write-Log "Application not found. Registering a new one..." -Level "INFO"
        $appCreatedInThisSession = $true
        $appDetails = New-M365Application
    }
}
catch {
    Write-Log "Failed to search for existing applications: $($_.Exception.Message)" -Level "ERROR"
    Write-Log "Application discovery failed; refusing to create a potentially duplicate application." -Level "ERROR"
    throw
}

$ApplicationId = $appDetails.appId
$appObjectId = Get-ApplicationObjectId -ApplicationId $ApplicationId

if (-not $appObjectId) {
    Write-Log "Error: Application ObjectId is missing! Cannot proceed." -Level "ERROR"
    exit
}

# ----------------------------------------
# Service Principal Lookup / Creation
# ----------------------------------------
try {
    Write-Log "Searching for existing Service Principal using Graph API..."
    $filter = "`$filter=appId eq '$ApplicationId'"
    $spResult = Invoke-MgGraphRequest -Method GET -Uri "$GraphEndpoint/v1.0/servicePrincipals?$filter"

    if ($spResult.value -and $spResult.value.Count -gt 0) {
        $servicePrincipal = $spResult.value[0]
        Write-Log "Service Principal already exists. ID: $($servicePrincipal.id)"
    }
    else {
        Write-Log "Service Principal not found. Attempting to create it..."
        try {
            $spBody = @{
                appId = $ApplicationId
            } | ConvertTo-Json

            $servicePrincipal = Invoke-MgGraphRequest -Method POST `
                -Uri "$GraphEndpoint/v1.0/servicePrincipals" `
                -Body $spBody `
                -ContentType "application/json"

            Write-Log "Service Principal created successfully. ID: $($servicePrincipal.id)"
        }
        catch {
            Write-Log "Failed to create Service Principal: $($_.Exception.Message)" -Level "ERROR"
            exit
        }
    }
}
catch {
    Write-Log "Failed to retrieve Service Principal: $($_.Exception.Message)" -Level "ERROR"
    exit
}

Write-Log "Service Principal successfully retrieved: $($servicePrincipal.id)"

# ----------------------------------------
# Certificate Creation / Upload
# ----------------------------------------
Write-Log "Generating a self-signed certificate valid for 30 days..."
try {
    $cert = New-SelfSignedCertificate -CertStoreLocation Cert:\CurrentUser\My `
        -DnsName "$appName" `
        -Subject "CN=$appName" `
        -KeyAlgorithm RSA `
        -KeyLength 2048 `
        -KeyExportPolicy NonExportable `
        -HashAlgorithm SHA256 `
        -Provider "Microsoft Enhanced RSA and AES Cryptographic Provider" `
        -NotAfter (Get-Date).AddDays(30) -ErrorAction Stop
    Write-Log "Self-signed certificate created successfully. Thumbprint: $($cert.Thumbprint)"
}
catch {
    Write-Log "Failed to generate self-signed certificate: $($_.Exception.Message)" -Level "ERROR"
    return
}

$certFilename = "$appName-$PrimaryDomain-$($cert.Thumbprint).cer"
$certPath = Join-Path -Path $configDir -ChildPath $certFilename

Write-Log "Exporting the certificate to: $certPath"
try {
    Export-Certificate -Cert $cert -FilePath $certPath -ErrorAction Stop
    if (-not (Test-Path -Path $certPath)) {
        Write-Log "Failed to export the .cer file. Exiting..." -Level "ERROR"
        return
    }
    Write-Log "Certificate exported successfully to: $certPath"
}
catch {
    Write-Log "Failed to export the certificate: $($_.Exception.Message)" -Level "ERROR"
    return
}

# Shared helpers for adding the new certificate to the app registration.
# Both rely on script-scope variables set below: $newCertificate, $appDetails, $certPath.
Function Add-CertificateViaAddKey {
    param([string]$ProofToken)

    $addKeyBody = @{
        keyCredential      = $newCertificate
        passwordCredential = $null
    }
    if ($ProofToken) { $addKeyBody.proof = $ProofToken }
    $addKeyBodyJson = $addKeyBody | ConvertTo-Json -Depth 4

    $addKeyResult = Invoke-MgGraphRequest -Method POST -Uri "$GraphEndpoint/v1.0/applications/$($appDetails.Id)/addKey" `
        -Body $addKeyBodyJson `
        -ContentType "application/json" -ErrorAction Stop

    Write-Log "New certificate added successfully alongside existing certificates!" -Level "INFO"
    Write-Log "Added certificate key ID: $($addKeyResult.keyId)" -Level "INFO"
}

Function Add-CertificateViaPatchReconstruction {
    throw 'Automatic reconstruction refused: existing certificate credentials must be preserved. Use an authorized manual add or explicit replacement workflow.'
}

Function Test-MegCertificateReadback {
    param(
        [guid]$ApplicationObjectId,
        [guid]$ApplicationId,
        [byte[]]$PublicBytes,
        [datetime]$Now = [datetime]::UtcNow,
        [object[]]$PreserveKeyIds = @(),
        [string]$Endpoint,
        [scriptblock]$ReadRequest = { param($Uri) Invoke-MgGraphRequest -Method GET -Uri $Uri -ErrorAction Stop }
    )
    $app = & $ReadRequest "$Endpoint/v1.0/applications/$($ApplicationObjectId)?%24select=id,appId,keyCredentials"
    if ($app.id -ne $ApplicationObjectId.ToString() -or $app.appId -ne $ApplicationId.ToString() -or $null -eq $app.keyCredentials) {
        throw 'Certificate read-back application identity or credentials unavailable.'
    }
    foreach ($keyId in $PreserveKeyIds) {
        if (-not @($app.keyCredentials | Where-Object { $_.keyId -eq $keyId }).Count) { throw 'Previously registered certificate missing after upload.' }
    }
    $encoded = [Convert]::ToBase64String($PublicBytes)
    $matchingCredentials = @($app.keyCredentials | Where-Object {
        $_.type -eq 'AsymmetricX509Cert' -and $_.usage -eq 'Verify' -and $_.key -ceq $encoded -and
        $_.keyId -and $_.startDateTime -and $_.endDateTime -and
        ([datetimeoffset]$_.startDateTime).UtcDateTime -le $Now.ToUniversalTime() -and
        ([datetimeoffset]$_.endDateTime).UtcDateTime -gt $Now.ToUniversalTime()
    })
    if ($matchingCredentials.Count -ne 1) { throw 'Expected active certificate was not uniquely verified by public certificate bytes.' }
    return $true
}

Write-Log "Uploading certificate to Azure AD application..."
try {
    $certBytes = [System.IO.File]::ReadAllBytes($certPath)
    $certificateValue = [System.Convert]::ToBase64String($certBytes)
    if (-not $cert.HasPrivateKey -or $certificateValue -cne [Convert]::ToBase64String($cert.RawData)) { throw "Local certificate export does not match the private-key certificate." }
    $beforeUpload = Invoke-MgGraphRequest -Method GET -Uri "$GraphEndpoint/v1.0/applications/$($appDetails.Id)?%24select=id,appId,keyCredentials" -ErrorAction Stop
    if ($beforeUpload.id -ne $appDetails.Id -or $beforeUpload.appId -ne $ApplicationId -or $null -eq $beforeUpload.keyCredentials) { throw "Cannot verify existing certificate inventory." }
    $preserveKeyIds = @()
    if (-not $NewCert) {
        $preserveKeyIds = @($beforeUpload.keyCredentials | ForEach-Object { if (-not $_.keyId) { throw "Existing certificate ID unavailable." }; $_.keyId })
    }

    $certStart = $cert.NotBefore.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    $certEnd = $cert.NotAfter.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")

    $newCertificate = @{
        type          = "AsymmetricX509Cert"
        usage         = "Verify"
        key           = $certificateValue
        displayName   = "$appName-Cert"
        startDateTime = $certStart
        endDateTime   = $certEnd
    }

    if ($NewCert) {
        Write-Log "NEW CERT MODE: Replacing existing certificates with new certificate..." -Level "INFO"
        Write-Log "This will overwrite any existing certificates in the Azure AD application." -Level "WARNING"
        if ((Read-Host "Type REPLACE to confirm removal of all existing application certificates") -cne "REPLACE") { throw "Certificate replacement cancelled." }

        $keyCredentialBody = @{
            keyCredentials = @($newCertificate)
        } | ConvertTo-Json -Depth 4

        try {
            Invoke-MgGraphRequest -Method PATCH -Uri "$GraphEndpoint/v1.0/applications/$($appDetails.Id)" `
                -Body $keyCredentialBody `
                -ContentType "application/json" -ErrorAction Stop

            Write-Log "Certificate uploaded successfully! Existing certificates have been replaced." -Level "INFO"
            Write-Log "Certificate display name: $($newCertificate.displayName)" -Level "INFO"
        }
        catch {
            Write-Log "Failed to upload certificate: $($_.Exception.Message)" -Level "ERROR"
            if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
                Write-Log "Raw Graph response omitted for credential protection." -Level "ERROR"
            }
            Write-Log "Certificate upload failed. You may need to manually add the certificate." -Level "WARNING"
            throw
        }
    }
    else {
        Write-Log "Retrieving existing certificates from application..."
        $existingApp = $beforeUpload

        if ($existingApp.keyCredentials -and $existingApp.keyCredentials.Count -gt 0) {
            Write-Log "Found $($existingApp.keyCredentials.Count) existing certificate(s) in Azure AD application."

            $duplicateFound = $false
            foreach ($existingCert in $existingApp.keyCredentials) {
                if ($existingCert.key -eq $certificateValue) {
                    Write-Log "Certificate with same content already exists. Skipping upload..." -Level "WARNING"
                    $duplicateFound = $true
                    break
                }
            }

            if (-not $duplicateFound) {
                Write-Log "Automatically adding new certificate alongside existing certificates..." -Level "INFO"

                $validExistingCert = $null
                foreach ($existingCert in $existingApp.keyCredentials) {
                    try {
                        $endDate = [DateTime]::Parse($existingCert.endDateTime)
                        if ($endDate -gt (Get-Date)) {
                            $localCert = Get-ChildItem -Path "Cert:\CurrentUser\My" | Where-Object {
                                $_.RawData -and [System.Convert]::ToBase64String($_.RawData) -eq $existingCert.key
                            }
                            if ($localCert -and $localCert.HasPrivateKey) {
                                $validExistingCert = @{
                                    LocalCert = $localCert
                                    KeyId     = $existingCert.keyId
                                }
                                Write-Log "Found valid existing certificate with private key access for proof-of-possession" -Level "INFO"
                                break
                            }
                        }
                    }
                    catch {
                        continue
                    }
                }

                if ($validExistingCert) {
                    try {
                        Write-Log "Generating proof-of-possession token..." -Level "INFO"

                        $jwtHeader = @{
                            alg = "RS256"
                            typ = "JWT"
                            x5t = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($validExistingCert.LocalCert.Thumbprint)) -replace '\+', '-' -replace '/', '_' -replace '='
                        } | ConvertTo-Json -Compress

                        $now = [Math]::Floor((Get-Date -UFormat %s))
                        $jwtPayload = @{
                            aud = "00000002-0000-0000-c000-000000000000"
                            iss = $appDetails.appId
                            nbf = $now
                            exp = $now + 600
                        } | ConvertTo-Json -Compress

                        $jwtHeaderEncoded = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($jwtHeader)) -replace '\+', '-' -replace '/', '_' -replace '='
                        $jwtPayloadEncoded = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($jwtPayload)) -replace '\+', '-' -replace '/', '_' -replace '='

                        $signatureData = "$jwtHeaderEncoded.$jwtPayloadEncoded"
                        $signatureBytes = [System.Text.Encoding]::UTF8.GetBytes($signatureData)

                        $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($validExistingCert.LocalCert)
                        $signature = $rsa.SignData($signatureBytes, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
                        $signatureEncoded = [System.Convert]::ToBase64String($signature) -replace '\+', '-' -replace '/', '_' -replace '='

                        $proofToken = "$jwtHeaderEncoded.$jwtPayloadEncoded.$signatureEncoded"

                        Write-Log "Adding new certificate using addKey method with proof-of-possession..." -Level "INFO"
                        Add-CertificateViaAddKey -ProofToken $proofToken
                    }
                    catch {
                        Write-Log "AddKey method with proof-of-possession failed: $($_.Exception.Message)" -Level "WARNING"
                        if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
                            Write-Log "Raw Graph response omitted for credential protection." -Level "WARNING"
                        }

                        try {
                            Write-Log "Attempting addKey method without proof-of-possession..." -Level "INFO"
                            Add-CertificateViaAddKey
                        }
                        catch {
                            Write-Log "AddKey without proof also failed: $($_.Exception.Message)" -Level "WARNING"
                            Write-Log "Using enhanced PATCH method as final attempt..." -Level "INFO"
                            Add-CertificateViaPatchReconstruction
                        }
                    }
                }
                else {
                    Write-Log "No valid existing certificates with private key access found for proof-of-possession." -Level "INFO"
                    Write-Log "Attempting addKey method without proof-of-possession (may work for some tenants)..." -Level "INFO"

                    try {
                        Add-CertificateViaAddKey
                    }
                    catch {
                        Write-Log "AddKey without proof-of-possession failed: $($_.Exception.Message)" -Level "WARNING"
                        Write-Log "Attempting enhanced PATCH method with certificate reconstruction..." -Level "INFO"
                        Add-CertificateViaPatchReconstruction
                    }
                }
            }
        }
        else {
            Write-Log "No existing certificates found. Uploading new certificate..."

            $keyCredentialBody = @{
                keyCredentials = @($newCertificate)
            } | ConvertTo-Json -Depth 4

            Invoke-MgGraphRequest -Method PATCH -Uri "$GraphEndpoint/v1.0/applications/$($appDetails.Id)" `
                -Body $keyCredentialBody `
                -ContentType "application/json" -ErrorAction Stop

            Write-Log "Certificate uploaded successfully!" -Level "INFO"
        }
    }

    if (-not (Test-MegCertificateReadback -ApplicationObjectId $appDetails.Id -ApplicationId $ApplicationId -PublicBytes $certBytes -PreserveKeyIds $preserveKeyIds -Endpoint $GraphEndpoint)) { throw "Certificate read-back failed." }
    Write-Log "Certificate independently verified; local configuration may now be saved." -Level "INFO"
    Write-Log "Local certificate file created at: $certPath" -Level "INFO"
}
catch {
    Write-Log "Failed to upload certificate to Azure AD: $($_.Exception.Message)" -Level "ERROR"
    if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
        Write-Log "Raw Graph response omitted for credential protection." -Level "ERROR"
    }
    Write-Log "Certificate upload failed; existing configuration will not be replaced." -Level "ERROR"
    throw
}

# ----------------------------------------
# Save Configuration (JSON, no client secret)
# ----------------------------------------
$configFilePath = Join-Path -Path $configDir -ChildPath "m365Config.json"
$configContent = @{
    AppId                 = $ApplicationId
    TenantId              = $tenantId
    PrimaryDomain         = $PrimaryDomain
    CertificateThumbprint = $cert.Thumbprint
}

$configJson = $configContent | ConvertTo-Json -Depth 3
try {
    Set-Content -LiteralPath $configFilePath -Value $configJson -Encoding UTF8 -ErrorAction Stop
    Write-Log "Configuration saved to $configFilePath"
}
catch {
    Write-Log "Configuration save failed: $($_.Exception.Message)" -Level "ERROR"
    throw
}

# ----------------------------------------
# Admin consent / API permissions flags
# ----------------------------------------
$needsAdminConsent = $appCreatedInThisSession
$needsApiPermissions = $appCreatedInThisSession

if ($needsAdminConsent) {
    Write-Log "Application was created in this session - admin consent and API permissions required." -Level "INFO"
}
else {
    if ($NewCert) {
        Write-Log "Existing application - running in -NewCert mode. Only rotating certificate; no new admin consent requested." -Level "INFO"
    }
    else {
        Write-Log "Using existing application - admin consent and API permissions not required." -Level "INFO"
    }
}

if ($needsApiPermissions) {
    Set-ApiPermissions -AppId $appDetails.Id
}
else {
    Write-Log "Skipping API permission assignment - using existing application with existing permissions." -Level "INFO"
}

if ($needsAdminConsent) {
    Write-Log "Admin consent is required for API permissions."

    $autoConsentOk = $false
    try {
        $autoConsentOk = Grant-AdminConsent -ServicePrincipalId $servicePrincipal.id
    }
    catch {
        Write-Log "Programmatic consent threw: $($_.Exception.Message)" -Level "WARNING"
        $autoConsentOk = $false
    }

    if ($autoConsentOk) {
        Write-Log "Admin consent granted programmatically. No browser sign-in needed." -Level "INFO"
        Write-Log "Waiting 30 seconds for Azure propagation..."
        Start-Sleep -Seconds 30
    }
    else {
        Write-Log "Programmatic admin consent failed (likely insufficient privileges or tenant policy). Falling back to manual consent URL." -Level "WARNING"
        $adminConsentUrl = "$LoginEndpoint/$tenantId/adminconsent?client_id=$($appDetails.AppId)"

        Write-Host "============================================================"
        Write-Host "ADMIN CONSENT REQUIRED (manual fallback)"
        Write-Host "============================================================"
        Write-Host "Open the following URL in your browser and grant admin consent:"
        Write-Host "$adminConsentUrl" -ForegroundColor Yellow
        Write-Host "Once admin consent is granted, press [Enter] to continue..."
        Read-Host

        Write-Log "Waiting 30 seconds for Azure propagation..."
        Start-Sleep -Seconds 30
    }
}
else {
    Write-Log "Skipping admin consent (existing application path)." -Level "INFO"
    Write-Log "Waiting 10 seconds for permission updates to propagate..." -Level "INFO"
    Start-Sleep -Seconds 10
}

# ----------------------------------------
# Exchange Administrator Role (new apps only)
# ----------------------------------------
if ($appCreatedInThisSession) {
    Write-Log "Application was created in this session - checking Exchange Administrator role assignment..." -Level "INFO"

    Write-Log "Checking if Exchange Administrator role is activated..."
    $roleTemplateId = "29232cdf-9323-42fd-ade2-1d097af3e4de"

    try {
        $filter = "`$filter=roleTemplateId eq '$roleTemplateId'"
        $roleResult = Invoke-MgGraphRequest -Method GET -Uri "$GraphEndpoint/v1.0/directoryRoles?$filter"

        if ($roleResult.value -and $roleResult.value.Count -gt 0) {
            $exchangeAdminRole = $roleResult.value[0]
            Write-Log "Exchange Administrator role is already activated. Role ID: $($exchangeAdminRole.id)"
        }
        else {
            Write-Log "Activating Exchange Administrator role..."
            $roleBody = @{
                roleTemplateId = $roleTemplateId
            } | ConvertTo-Json

            $exchangeAdminRole = Invoke-MgGraphRequest -Method POST `
                -Uri "$GraphEndpoint/v1.0/directoryRoles" `
                -Body $roleBody `
                -ContentType "application/json"

            Write-Log "Exchange Administrator role activated. Role ID: $($exchangeAdminRole.id)"
            Start-Sleep -Seconds 30
        }
    }
    catch {
        Write-Log "Failed to activate Exchange Administrator role: $($_.Exception.Message)" -Level "ERROR"
        Write-Log "Continuing with script - Exchange role assignment may need manual setup." -Level "WARNING"
        $exchangeAdminRole = $null
    }

    if ($exchangeAdminRole) {
        Write-Log "Exchange Administrator Role ID: $($exchangeAdminRole.id)"

        Write-Log "Checking if Exchange Administrator role is already assigned to Service Principal..."
        try {
            $membersResult = Invoke-MgGraphRequest -Method GET -Uri "$GraphEndpoint/v1.0/directoryRoles/$($exchangeAdminRole.id)/members"
            $existingAssignment = $membersResult.value | Where-Object { $_.id -eq $servicePrincipal.id }

            if ($existingAssignment) {
                Write-Log "Exchange Administrator role is already assigned." -Level "INFO"
            }
            else {
                Write-Log "Assigning Exchange Administrator role..."

                $body = @{
                    "@odata.id" = "$GraphEndpoint/v1.0/directoryObjects/$($servicePrincipal.id)"
                } | ConvertTo-Json

                try {
                    Invoke-MgGraphRequest -Method POST `
                        -Uri "$GraphEndpoint/v1.0/directoryRoles/$($exchangeAdminRole.id)/members/`$ref" `
                        -Body $body `
                        -ContentType "application/json"

                    Write-Log "Exchange Administrator role successfully assigned." -Level "INFO"
                    Start-Sleep -Seconds 30
                }
                catch {
                    $originalError = $_.Exception.Message

                    if ($originalError -like "*already exists*" -or $originalError -like "*BadRequest*" -or $_.ErrorDetails.Message -like "*already exists*") {
                        Write-Log "Role assignment failed with BadRequest - likely already assigned. Verifying..." -Level "WARNING"

                        try {
                            $recheckResult = Invoke-MgGraphRequest -Method GET -Uri "$GraphEndpoint/v1.0/directoryRoles/$($exchangeAdminRole.id)/members"
                            $recheckAssignment = $recheckResult.value | Where-Object { $_.id -eq $servicePrincipal.id }

                            if ($recheckAssignment) {
                                Write-Log "Confirmed: Exchange Administrator role is already assigned to service principal." -Level "INFO"
                                Write-Log "Role assignment verification successful - continuing with script." -Level "INFO"
                            }
                            else {
                                Write-Log "Role assignment verification failed - service principal not found in role members." -Level "WARNING"
                                Write-Log "Original error: $originalError" -Level "ERROR"
                                Write-Log "Please manually verify Exchange Administrator role assignment in Azure AD." -Level "ERROR"
                            }
                        }
                        catch {
                            Write-Log "Failed to verify role assignment: $($_.Exception.Message)" -Level "WARNING"
                            Write-Log "Exchange role assignment remains unverified; manual verification required." -Level "WARNING"
                        }
                    }
                    else {
                        Write-Log "Failed to assign Exchange Administrator role: $originalError" -Level "ERROR"
                        Write-Log "Error Details: Please manually assign the Exchange Administrator role to the service principal in Azure AD." -Level "ERROR"
                    }
                }
            }
        }
        catch {
            Write-Log "Failed to check role assignment: $($_.Exception.Message)" -Level "ERROR"
            Write-Log "Continuing with script execution. Exchange Administrator role may need to be assigned manually." -Level "WARNING"
        }
    }
}
else {
    Write-Log "Using existing application - skipping Exchange Administrator role assignment." -Level "INFO"
}

# ----------------------------------------
# Read-only permission / consent / role verification (all setup paths)
# ----------------------------------------
try {
    $verificationResources = @(
        @{ Label = 'Graph'; AppId = $script:graphResourceAppId; Permissions = $script:graphPermissions },
        @{ Label = 'Exchange'; AppId = $script:exchangeResourceAppId; Permissions = $script:exchangePermissions }
    )
    $verification = Test-MegPermissionReadback -TenantId $tenantId -ApplicationId $ApplicationId -ApplicationObjectId $appObjectId -ServicePrincipalId $servicePrincipal.id -Endpoint $GraphEndpoint -Resources $verificationResources
    Write-Log "Independent read-back: $($verification.Verified)/$($verification.Expected) expected permission entries verified; Exchange Administrator: $($verification.ExchangeAdministrator); status: $($verification.Status)"
    foreach ($entry in $verification.Permissions) {
        $level = if ($entry.Manifest -eq 'Present' -and $entry.Definition -eq 'Valid' -and $entry.Consent -eq 'Granted') { 'INFO' } else { 'WARNING' }
        Write-Log "$($entry.Resource) $($entry.Name) [$($entry.RoleId)]: manifest=$($entry.Manifest), definition=$($entry.Definition), consent=$($entry.Consent)" -Level $level
    }
    if ($verification.Note) { Write-Log $verification.Note -Level 'WARNING' }
    foreach ($extra in $verification.ExtraAssignments) { Write-Log "Unexpected assignment on reviewed resource: $($extra.resourceId)/$($extra.appRoleId)" -Level 'WARNING' }
    if ($verification.Status -ne 'Verified') { Write-Log 'Permission verification incomplete; do not assume collection readiness. No automatic repair attempted.' -Level 'WARNING' }
    $reportPath = Join-Path $configDir ("permission-verification-{0}-{1}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N'))
    $verification | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $reportPath -Encoding UTF8 -ErrorAction Stop
    Write-Log "Permission verification report: $reportPath"
}
catch { Write-Log 'Independent permission verification or report write failed; readiness remains unverified.' -Level 'WARNING' }

# ----------------------------------------
# Load Config Back In (for command generation)
# ----------------------------------------
if (-not (Test-Path -Path $configFilePath)) {
    Write-Log "Error: Configuration file not found at $configFilePath. Exiting..." -Level "ERROR"
    exit
}

try {
    $configContent = Get-Content -LiteralPath $configFilePath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
}
catch {
    Write-Log "Error: Failed to load or parse configuration file. Ensure it's valid JSON. Error: $($_.Exception.Message)" -Level "ERROR"
    exit
}

if (-not $configContent.PSObject.Properties['AppId'] -or
    -not $configContent.PSObject.Properties['TenantId'] -or
    -not $configContent.PSObject.Properties['CertificateThumbprint'] -or
    -not $configContent.PSObject.Properties['PrimaryDomain']) {
    Write-Log "Error: Missing required properties in the configuration file. Exiting..." -Level "ERROR"
    exit
}

$ApplicationId = $configContent.AppId
$TenantId = $configContent.TenantId
$PrimaryDomain = $configContent.PrimaryDomain

# ----------------------------------------
# Command Output Helpers
# ----------------------------------------
$commandLogFile = Join-Path -Path $outputDir -ChildPath "log.txt"
if (-not (Test-Path -Path $commandLogFile)) {
    Write-Host "[INFO] Creating log file: $commandLogFile"
    New-Item -ItemType File -Path $commandLogFile -Force | Out-Null
}

$commandOutputFilePath = Join-Path -Path $outputDir -ChildPath "command_output.txt"

Function Write-CommandOutput {
    param (
        [string]$Message,
        [string]$ForegroundColor = "White"
    )

    if (-not (Test-Path -Path $commandOutputFilePath)) {
        New-Item -ItemType File -Path $commandOutputFilePath -Force | Out-Null
    }

    # Console output: NO timestamps, just the message
    if ($Message -ne "") {
        Write-Host ""
        Write-Host $Message -ForegroundColor $ForegroundColor
        Write-Host ""
    }

    # File output: same as console, no timestamps
    try {
        Add-Content -Path $commandOutputFilePath -Value ""
        Add-Content -Path $commandOutputFilePath -Value $Message
        Add-Content -Path $commandOutputFilePath -Value ""
    }
    catch {
        Write-Host "[ERROR] Failed to write command to command output file: $($_.Exception.Message)" -ForegroundColor Red
    }

    # NOTE: intentionally NOT calling Write-Log here
}


# ----------------------------------------
# Disconnect from MgGraph
# ----------------------------------------
$StayConnected = $false

if (-not $StayConnected) {
    try {
        Disconnect-MgGraph | Out-Null
        Write-Host "[INFO] Disconnected from Microsoft Graph."
    }
    catch {
        Write-Host "[WARNING] Disconnect-MgGraph threw an error (continuing anyway): $($_.Exception.Message)" -ForegroundColor Yellow
    }
}
else {
    Write-Host "[INFO] The connection to Microsoft Graph is still active." -ForegroundColor Yellow
    Write-Host "To manually disconnect, run: Disconnect-MgGraph"
}
'@

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

# ----------------------------------------
# XAML
# ----------------------------------------
[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="M.E.G. - Microsoft Extractor GUI"
        Height="940"
        Width="1120"
        MinHeight="640"
        MinWidth="900"
        WindowStartupLocation="CenterScreen"
        FontFamily="Segoe UI" FontSize="12" Background="#F3F6FA" Foreground="#20364C">
    <Window.Icon>
        <DrawingImage>
            <DrawingImage.Drawing>
                <DrawingGroup>
                    <GeometryDrawing Brush="#142C46" Geometry="M0,0 H64 V64 H0 Z"/>
                    <GeometryDrawing Brush="#64C8E8" Geometry="M32,5 L56,15 V32 C56,46 44,55 32,60 C20,55 8,46 8,32 V15 Z"/>
                    <GeometryDrawing Brush="#142C46" Geometry="M32,9 L52,17 V32 C52,44 42,51 32,56 C22,51 12,44 12,32 V17 Z"/>
                    <GeometryDrawing Brush="#E2EFFF" Geometry="M19,20 H29 V30 H19 Z M34,20 H44 V30 H34 Z M19,35 H29 V45 H19 Z"/>
                    <GeometryDrawing Brush="#64C8E8" Geometry="M39,32 A9,9 0 1 1 38.99,32 Z M44,46 L47,43 L55,51 L52,54 Z"/>
                    <GeometryDrawing Brush="#142C46" Geometry="M39,36 A5,5 0 1 1 38.99,36 Z"/>
                </DrawingGroup>
            </DrawingImage.Drawing>
        </DrawingImage>
    </Window.Icon>
    <Window.Resources>
        <Style TargetType="Button">
            <Setter Property="Padding" Value="8,4"/>
            <Setter Property="MinHeight" Value="28"/>
        </Style>
        <Style x:Key="PrimaryAction" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="#287CA5"/>
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="BorderBrush" Value="#195B7E"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Style.Triggers>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="#E1E7EF"/>
                    <Setter Property="Foreground" Value="#687789"/>
                    <Setter Property="BorderBrush" Value="#C2CDD9"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style TargetType="GroupBox">
            <Setter Property="Padding" Value="4"/>
            <Setter Property="BorderBrush" Value="#B8C6D6"/>
        </Style>
        <Style TargetType="TabItem">
            <Setter Property="Padding" Value="9,6"/>
        </Style>
    </Window.Resources>

    <Grid Margin="10">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <Border Background="#142C46" CornerRadius="6" Padding="12,9" Margin="0,0,0,10">
            <DockPanel>
                <TextBlock Name="txtBrandVersion" DockPanel.Dock="Right" Foreground="#C7E9F5" VerticalAlignment="Center"/>
                <StackPanel Orientation="Horizontal">
                    <Image Source="{Binding Icon, RelativeSource={RelativeSource AncestorType=Window}}" Width="36" Height="36" Margin="0,0,12,0"/>
                    <StackPanel>
                        <TextBlock Text="M.E.G.  |  Microsoft Extractor GUI" FontSize="18" FontWeight="SemiBold" Foreground="White"/>
                        <TextBlock Text="Microsoft 365 forensic collection" Foreground="#C7E9F5"/>
                    </StackPanel>
                </StackPanel>
            </DockPanel>
        </Border>

        <Grid Grid.Row="1" Margin="0,0,0,10">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="Auto"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBlock Text="Tenant:" VerticalAlignment="Center" Margin="0,0,10,0"/>
            <ComboBox Name="cmbTenant" Grid.Column="1" Height="26"/>
            <StackPanel Grid.Column="2" Orientation="Horizontal" Margin="10,0,0,0">
                <Button Name="btnRefresh"   Content="Refresh"          Width="90"  Margin="0,0,6,0"/>
                <Button Name="btnTestUal"   Content="Test UAL Status"  Width="130" Margin="0,0,6,0"/>
                <Button Name="btnUninstall" Content="Uninstall Tenant" Width="140"/>
            </StackPanel>
        </Grid>

        <Grid Grid.Row="2" Margin="0,0,0,6">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="150"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="145"/>
                <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>
            <TextBlock Text="Primary Domain:" Grid.Row="0" Grid.Column="0" VerticalAlignment="Center"/>
            <TextBox Name="txtDomain" Grid.Row="0" Grid.Column="1" IsReadOnly="True" MinHeight="24"/>
            <TextBlock Text="Output Directory:" Grid.Row="0" Grid.Column="2" Margin="10,0,0,0" VerticalAlignment="Center"/>
            <TextBox Name="txtOutputDir" Grid.Row="0" Grid.Column="3" MinHeight="24"/>
            <TextBlock Text="Tenant ID:" Grid.Row="1" Grid.Column="0" Margin="0,4,0,0" VerticalAlignment="Center"/>
            <TextBox Name="txtTenantId" Grid.Row="1" Grid.Column="1" IsReadOnly="True" Margin="0,4,0,0" MinHeight="24"/>
            <TextBlock Text="App ID:" Grid.Row="1" Grid.Column="2" Margin="10,4,0,0" VerticalAlignment="Center"/>
            <TextBox Name="txtAppId" Grid.Row="1" Grid.Column="3" IsReadOnly="True" Margin="0,4,0,0" MinHeight="24"/>
            <TextBlock Text="Certificate Thumbprint:" Grid.Row="2" Grid.Column="0" Margin="0,4,0,0" VerticalAlignment="Center"/>
            <TextBox Name="txtThumbprint" Grid.Row="2" Grid.Column="1" Grid.ColumnSpan="3" IsReadOnly="True" Margin="0,4,0,0" MinHeight="24"/>
        </Grid>

        <Expander Name="expValidation" Grid.Row="3" Header="Validation Results" IsExpanded="True" Margin="0,0,0,6">
            <StackPanel Margin="6">
                <TextBlock Text="Errors:" FontWeight="SemiBold"/>
                <TextBox Name="txtErrors" Foreground="DarkRed" IsReadOnly="True" Height="40" VerticalScrollBarVisibility="Auto" TextWrapping="Wrap"/>
                <TextBlock Text="Warnings:" FontWeight="SemiBold" Margin="0,6,0,0"/>
                <TextBox Name="txtWarnings" Foreground="DarkGoldenrod" IsReadOnly="True" Height="40" VerticalScrollBarVisibility="Auto" TextWrapping="Wrap"/>
            </StackPanel>
        </Expander>

        <TabControl Grid.Row="4" Name="tabMain">
            <TabItem Header="M365 Command Builder">
                <Grid Margin="0,8,0,0">
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="440"/>
                        <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>

                    <GroupBox Header="Log Collection Selection (Categorized)" Grid.Column="0" Margin="0,0,10,0">
                        <DockPanel>
                            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="6,6,6,4">
                                <Button Name="btnSelectAll" Content="Select Standard" Width="120" Margin="0,0,6,0"
                                        ToolTip="Selects all broad-collection cmdlets. Skips targeted/per-user items (Show-MailboxRules, MailboxAuditLog, Get-UAL classic, Email/Attachment/Show-Email, Sessions/MessageIDs, Show-TransportRules, MessageTrace) - tick those individually."/>
                                <Button Name="btnSelectNone" Content="Select None" Width="100"/>
                            </StackPanel>
                            <ScrollViewer VerticalScrollBarVisibility="Auto">
                                <StackPanel Margin="6">
                                    <TextBlock Text="EXO - Mailbox" FontWeight="SemiBold" Margin="0,4,0,4"/>
                                    <CheckBox Name="cbMailboxAuditStatus" Content="MailboxAuditStatus (Get-MailboxAuditStatus)"/>
                                    <CheckBox Name="cbMailboxPermissions" Content="MailboxPermissions (Get-MailboxPermissions)"/>
                                    <CheckBox Name="cbMailboxRules"       Content="MailboxRules (Get-MailboxRules)"/>
                                    <CheckBox Name="cbShowMailboxRules"   Content="Show MailboxRules (Show-MailboxRules)"/>

                                    <TextBlock Text="EXO - Audit Logs" FontWeight="SemiBold" Margin="0,8,0,4"/>
                                    <CheckBox Name="cbAdminAuditLog"      Content="AdminAuditLog (Get-AdminAuditLog)"/>
                                    <CheckBox Name="cbMailboxAuditLog"    Content="MailboxAuditLog (Get-MailboxAuditLog)"/>
                                    <CheckBox Name="cbUALClassic"         Content="Unified Audit Log via EXO (Get-UAL)"/>

                                    <TextBlock Text="EXO - Mail Items Accessed" FontWeight="SemiBold" Margin="0,8,0,4"/>
                                    <CheckBox Name="cbSessions"           Content="Sessions (Get-Sessions)"/>
                                    <CheckBox Name="cbMessageIDs"         Content="MessageIDs (Get-MessageIDs)"/>

                                    <TextBlock Text="EXO - Transport" FontWeight="SemiBold" Margin="0,8,0,4"/>
                                    <CheckBox Name="cbTransportRules"     Content="TransportRules (Get-TransportRules)"/>
                                    <CheckBox Name="cbShowTransportRules" Content="Show TransportRules (Show-TransportRules)"/>
                                    <CheckBox Name="cbMessageTrace"       Content="90 Day MessageTraceLog (Get-MessageTraceLog)"/>

                                    <Separator Margin="0,8,0,8"/>

                                    <TextBlock Text="Graph - Identity" FontWeight="SemiBold" Margin="0,4,0,4"/>
                                    <CheckBox Name="cbUsers"              Content="Users (Get-Users)"/>
                                    <CheckBox Name="cbAdminUsers"         Content="AdminUsers (Get-AdminUsers)"/>
                                    <CheckBox Name="cbMFA"                Content="MFA (Get-MFA)"/>
                                    <CheckBox Name="cbRisky"              Content="RiskyDetections (Get-RiskyDetections)"/>
                                    <CheckBox Name="cbRiskyUsers"         Content="RiskyUsers (Get-RiskyUsers)"/>
                                    <CheckBox Name="cbAuth"               Content="OAuth Permissions (Get-OAuthPermissionsGraph)"/>

                                    <TextBlock Text="Graph - Devices &amp; Groups" FontWeight="SemiBold" Margin="0,8,0,4"/>
                                    <CheckBox Name="cbDevices"            Content="Devices (Get-Devices)"/>
                                    <CheckBox Name="cbGroups"             Content="Groups (Get-Groups)"/>
                                    <CheckBox Name="cbGroupMembers"       Content="GroupMembers (Get-GroupMembers)"/>
                                    <CheckBox Name="cbDynamicGroups"      Content="DynamicGroups (Get-DynamicGroups)"/>

                                    <TextBlock Text="Graph - Policies &amp; Posture" FontWeight="SemiBold" Margin="0,8,0,4"/>
                                    <CheckBox Name="cbConditionalAccess"  Content="ConditionalAccessPolicies (Get-ConditionalAccessPolicies)"/>
                                    <CheckBox Name="cbSecurityDefaults"   Content="EntraSecurityDefaults (Get-EntraSecurityDefaults)"/>
                                    <CheckBox Name="cbSecureScore"        Content="SecureScore (Get-SecureScore)"/>
                                    <CheckBox Name="cbSecurityAlerts"     Content="SecurityAlerts (Get-SecurityAlerts)"/>

                                    <TextBlock Text="Graph - Roles &amp; Licenses" FontWeight="SemiBold" Margin="0,8,0,4"/>
                                    <CheckBox Name="cbAllRoleActivity"    Content="AllRoleActivity (Get-AllRoleActivity)"/>
                                    <CheckBox Name="cbPIMAssignments"     Content="PIMAssignments (Get-PIMAssignments)"/>
                                    <CheckBox Name="cbLicenses"           Content="LicensesByUser (Get-LicensesByUser)"/>
                                    <CheckBox Name="cbAllLicenses"        Content="Licenses (Get-Licenses)"/>

                                    <TextBlock Text="Graph - Logs" FontWeight="SemiBold" Margin="0,8,0,4"/>
                                    <CheckBox Name="cbGraphAudit"         Content="GraphEntraAuditLogs (Get-GraphEntraAuditLogs)"/>
                                    <CheckBox Name="cbGraphSignin"        Content="GraphEntraSignInLogs (Get-GraphEntraSignInLogs)"/>
                                    <CheckBox Name="cbMailboxRulesGraph"  Content="MailboxRules via Graph (Get-MailboxRulesGraph)"/>

                                    <TextBlock Text="Graph - Email" FontWeight="SemiBold" Margin="0,8,0,4"/>
                                    <CheckBox Name="cbEmail"              Content="Email (Get-Email)"/>
                                    <CheckBox Name="cbAttachment"         Content="Attachment (Get-Attachment)"/>
                                    <CheckBox Name="cbShowEmail"          Content="Show Email (Show-Email)"/>

                                    <Separator Margin="0,8,0,8"/>

                                    <TextBlock Text="Unified Audit Log (UAL via Graph)" FontWeight="SemiBold" Margin="0,4,0,4"/>
                                    <Grid Margin="0,2,0,2">
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition Width="110"/>
                                            <ColumnDefinition Width="140"/>
                                            <ColumnDefinition Width="*"/>
                                        </Grid.ColumnDefinitions>
                                        <Grid.RowDefinitions>
                                            <RowDefinition Height="Auto"/>
                                            <RowDefinition Height="Auto"/>
                                            <RowDefinition Height="Auto"/>
                                        </Grid.RowDefinitions>

                                        <TextBlock Text="Last N days:"     Grid.Row="0" Grid.Column="0" VerticalAlignment="Center" Margin="0,2,4,2"/>
                                        <TextBox   Name="txtUalDaysBack"   Grid.Row="0" Grid.Column="1" Margin="0,2,0,2"
                                                   ToolTip="Pull UAL for the last N days from now. Ignored when Start date is set."/>

                                        <TextBlock Text="Start date:"      Grid.Row="1" Grid.Column="0" VerticalAlignment="Center" Margin="0,2,4,2"/>
                                        <DatePicker Name="dpUalStart"      Grid.Row="1" Grid.Column="1" Margin="0,2,0,2"/>

                                        <TextBlock Text="End date:"        Grid.Row="2" Grid.Column="0" VerticalAlignment="Center" Margin="0,2,4,2"/>
                                        <DatePicker Name="dpUalEnd"        Grid.Row="2" Grid.Column="1" Margin="0,2,0,2"
                                                    ToolTip="Optional. If left blank but Start is set, the window runs through now."/>
                                    </Grid>
                                    <TextBlock Margin="0,2,0,4" TextWrapping="Wrap" FontStyle="Italic" Foreground="#666"
                                               Text="Dates apply to Graph, Quick and selected classic UAL. Dates are UTC; end date includes that entire day (up to now). Pull all &gt; Start/End &gt; Last N days. Classic uses its module defaults if blank."/>
                                    <CheckBox Name="cbUalAll" Content="Request last 365 days" Margin="0,4,0,0"
                                              ToolTip="Requests the last 365 days; actual retention and availability vary. Quick UAL remains limited per operation."/>
                                    <CheckBox Name="cbUALTriage" Content="Quick UAL triage (EXO, limited results)" Margin="0,4,0,0"
                                              ToolTip="Uses Get-QuickUALOperations via existing EXO authentication; up to 5000 results per operation, not exhaustive. Custom operations override the preset. Uncheck for Graph UAL."/>
                                </StackPanel>
                            </ScrollViewer>
                        </DockPanel>
                    </GroupBox>

                    <GroupBox Grid.Column="1" Header="Generated Commands">
                        <TextBox Name="txtCommands"
                                 Margin="6"
                                 AcceptsReturn="True"
                                 VerticalScrollBarVisibility="Auto"
                                 HorizontalScrollBarVisibility="Auto"
                                 TextWrapping="NoWrap"
                                 IsReadOnly="True"
                                 FontFamily="Consolas"/>
                    </GroupBox>
                </Grid>
            </TabItem>

            <TabItem Header="Global Options">
                <ScrollViewer VerticalScrollBarVisibility="Auto" Margin="0,8,0,0">
                    <StackPanel Margin="16" MaxWidth="850" HorizontalAlignment="Left">
                    <TextBlock Text="Collection-wide options" FontSize="16" FontWeight="SemiBold" Margin="0,0,0,6"/>
                    <TextBlock Text="Set optional user filters and output preferences for supported commands." TextWrapping="Wrap" Margin="0,0,0,12"/>
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="180"/>
                            <ColumnDefinition Width="360"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <Grid.RowDefinitions>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                        </Grid.RowDefinitions>

                        <TextBlock Text="-UserIds:"           Grid.Row="0" Grid.Column="0" Margin="0,4,0,4"/>
                        <TextBox   Name="txtGlobalUserId"     Grid.Row="0" Grid.Column="1" Margin="0,5,0,5" MinHeight="28"
                                   ToolTip="One or more users (email/UPN/ID), separated by commas, semicolons, or spaces. Quoting and formatting are handled automatically per cmdlet; single-user cmdlets (Get-Users, Get-Email, etc.) get one command per user."/>

                        <TextBlock Text="-Output:"            Grid.Row="1" Grid.Column="0" Margin="0,4,0,4"/>
                        <ComboBox  Name="cmbGlobalOutput"     Grid.Row="1" Grid.Column="1" Margin="0,5,0,5" MinHeight="28">
                            <ComboBoxItem Content=""/>
                            <ComboBoxItem Content="CSV"/>
                            <ComboBoxItem Content="JSON"/>
                            <ComboBoxItem Content="JSONL"/>
                            <ComboBoxItem Content="SOF-ELK"/>
                        </ComboBox>

                        <TextBlock Text="-Encoding:"          Grid.Row="2" Grid.Column="0" Margin="0,4,0,4"/>
                        <ComboBox  Name="cmbGlobalEncoding"   Grid.Row="2" Grid.Column="1" Margin="0,5,0,5" MinHeight="28" IsEditable="True">
                            <ComboBoxItem Content=""/>
                            <ComboBoxItem Content="ASCII"/>
                            <ComboBoxItem Content="BigEndianUnicode"/>
                            <ComboBoxItem Content="Default"/>
                            <ComboBoxItem Content="OEM"/>
                            <ComboBoxItem Content="Unicode"/>
                            <ComboBoxItem Content="UTF7"/>
                            <ComboBoxItem Content="UTF8"/>
                            <ComboBoxItem Content="UTF32"/>
                        </ComboBox>

                        <TextBlock Text="-LogLevel:"          Grid.Row="3" Grid.Column="0" Margin="0,4,0,4"/>
                        <ComboBox  Name="cmbGlobalLogLevel"   Grid.Row="3" Grid.Column="1" Margin="0,5,0,5" MinHeight="28">
                            <ComboBoxItem Content=""/>
                            <ComboBoxItem Content="None"/>
                            <ComboBoxItem Content="Minimal"/>
                            <ComboBoxItem Content="Standard"/>
                            <ComboBoxItem Content="Debug"/>
                        </ComboBox>

                        <CheckBox  Name="cbGlobalMergeOutput" Grid.Row="4" Grid.Column="0" Grid.ColumnSpan="2" Margin="0,8,0,4" Content="-MergeOutput"/>

                        <TextBlock Grid.Row="6" Grid.Column="0" Grid.ColumnSpan="3" Margin="0,12,0,0" TextWrapping="Wrap"
                                   Text="Global switches are appended to every emitted cmdlet that supports them. Blank ComboBoxes are omitted. -UserIds, -Output, and -MergeOutput only apply to cmdlets that document them; the rest use their defaults."/>
                    </Grid>
                    </StackPanel>
                </ScrollViewer>
            </TabItem>

            <TabItem Header="Per-Cmdlet Options">
                <ScrollViewer VerticalScrollBarVisibility="Auto" Margin="0,8,0,0">
                    <StackPanel Margin="10">

                        <Expander Header="Get-UALGraph" FontWeight="SemiBold" Margin="0,0,0,10" Padding="8" Background="#E8EFF6" BorderBrush="#B8C6D6" BorderThickness="1">
                            <Grid Margin="10,8,10,10">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="180"/>
                                    <ColumnDefinition Width="260"/>
                                    <ColumnDefinition Width="20"/>
                                    <ColumnDefinition Width="180"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <TextBlock Text="-IpAddress:"        Grid.Row="0" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalIp"           Grid.Row="0" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="One or more IPs, separated by commas or spaces - emitted as a PowerShell array."/>

                                <TextBlock Text="-Service:"          Grid.Row="1" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalService"      Grid.Row="1" Grid.Column="1" Margin="0,4,0,4"/>

                                <TextBlock Text="-Keyword:"          Grid.Row="2" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalKeyword"      Grid.Row="2" Grid.Column="1" Margin="0,4,0,4"/>

                                <TextBlock Text="-RecordType:"       Grid.Row="3" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalRecordType"   Grid.Row="3" Grid.Column="1" Margin="0,4,0,4"/>

                                <TextBlock Text="-ObjectID:"         Grid.Row="4" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalObjectId"     Grid.Row="4" Grid.Column="1" Margin="0,4,0,4"/>

                                <TextBlock Text="-Operations:"       Grid.Row="5" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalOperations"   Grid.Row="5" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="Comma-separated operation names (spaces inside names are fine). Emitted as a PowerShell array. Used for Graph UAL or Quick UAL; overrides the Quick UAL preset."/>

                                <TextBlock Text="Max events per file:" Grid.Row="0" Grid.Column="3" Margin="10,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalMaxEvents"    Grid.Row="0" Grid.Column="4" Margin="0,4,0,4" Text="250000" ToolTip="Graph UAL split-file threshold, not a total collection limit."/>

                                <CheckBox  Name="cbUalSplitFiles"    Grid.Row="1" Grid.Column="3" Grid.ColumnSpan="2" Margin="10,8,0,4" Content="-SplitFiles" IsChecked="True" FontWeight="Normal"/>
                                <CheckBox  Name="cbUalUseV1"         Grid.Row="2" Grid.Column="3" Grid.ColumnSpan="2" Margin="10,4,0,4" Content="-UseV1" FontWeight="Normal"/>

                                <CheckBox Name="cbUalAuditDataOnly" Grid.Row="3" Grid.Column="3" Grid.ColumnSpan="2" Margin="10,4,0,4" Content="-AuditDataOnly (JSON)" FontWeight="Normal" ToolTip="JSON output only: removes the outer audit record metadata."/>
                                <TextBlock Text="Search name:" Grid.Row="4" Grid.Column="3" Margin="10,4,0,4" FontWeight="Normal"/>
                                <TextBox Name="txtUalSearchName" Grid.Row="4" Grid.Column="4" Margin="0,4,0,4" ToolTip="Optional safe name: letters, digits, underscore or hyphen. Blank generates a name."/>
                                <TextBlock Text="Existing search ID:" Grid.Row="5" Grid.Column="3" Margin="10,4,0,4" FontWeight="Normal"/>
                                <TextBox Name="txtUalSearchId" Grid.Row="5" Grid.Column="4" Margin="0,4,0,4" ToolTip="Graph only: GUID of existing search. Clear dates and search filters; use the original API endpoint."/>
                                <TextBlock Grid.Row="6" Grid.Column="0" Grid.ColumnSpan="5" Margin="0,12,0,0" TextWrapping="Wrap" FontWeight="Normal"
                                           Text="Search ID resumes an existing query, not a new search. AuditDataOnly removes wrapper metadata for JSON; JSONL and SOF-ELK already export AuditData upstream. Quick UAL uses the Operations field and its own limit below."/>
                            </Grid>
                        </Expander>

                        <Expander Header="Get-QuickUALOperations (EXO triage)" FontWeight="SemiBold" Margin="0,0,0,10" Padding="8" Background="#E8EFF6" BorderBrush="#B8C6D6" BorderThickness="1">
                            <StackPanel Margin="10">
                                <TextBlock Text="Maximum results per operation (1-5000)" FontWeight="Normal"/>
                                <TextBox Name="txtQuickUalMaxResults" Text="5000" Width="120" HorizontalAlignment="Left" Margin="0,4,0,4"/>
                                <TextBlock Text="Limited triage, not exhaustive acquisition. Uses operations above and the Command Builder dates." TextWrapping="Wrap" FontWeight="Normal"/>
                            </StackPanel>
                        </Expander>

                        <Expander Header="Get-UAL (EXO classic)" FontWeight="SemiBold" Margin="0,0,0,10" Padding="8" Background="#E8EFF6" BorderBrush="#B8C6D6" BorderThickness="1">
                            <Grid Name="gridUalClassicOpts" Margin="10,8,10,10">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="200"/>
                                    <ColumnDefinition Width="280"/>
                                    <ColumnDefinition Width="20"/>
                                    <ColumnDefinition Width="200"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <TextBlock Text="-Group:"                Grid.Row="0" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <ComboBox  Name="cmbUalClassicGroup"     Grid.Row="0" Grid.Column="1" Margin="0,4,0,4">
                                    <ComboBoxItem Content=""/>
                                    <ComboBoxItem Content="Exchange"/>
                                    <ComboBoxItem Content="Azure"/>
                                    <ComboBoxItem Content="SharePoint"/>
                                    <ComboBoxItem Content="Skype"/>
                                    <ComboBoxItem Content="Defender"/>
                                </ComboBox>

                                <TextBlock Text="-RecordType:"           Grid.Row="1" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalClassicRecordType" Grid.Row="1" Grid.Column="1" Margin="0,4,0,4"/>

                                <TextBlock Text="-Operation:"            Grid.Row="2" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalClassicOperation" Grid.Row="2" Grid.Column="1" Margin="0,4,0,4"/>

                                <TextBlock Text="-IPAddresses:"          Grid.Row="3" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalClassicIp"        Grid.Row="3" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="Comma-separated client IPs"/>

                                <TextBlock Text="-ObjectIDs:"            Grid.Row="4" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalClassicObjectIds" Grid.Row="4" Grid.Column="1" Margin="0,4,0,4"/>

                                <TextBlock Text="-Interval:"             Grid.Row="0" Grid.Column="3" Margin="10,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalClassicInterval"  Grid.Row="0" Grid.Column="4" Margin="0,4,0,4"
                                           ToolTip="Initial interval in decimal minutes, e.g. 0.5 or 60. Blank uses adaptive probing."/>

                                <TextBlock Text="-TargetEventsPerWindow:" Grid.Row="1" Grid.Column="3" Margin="10,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtUalClassicTargetEvents" Grid.Row="1" Grid.Column="4" Margin="0,4,0,4"
                                           ToolTip="Default 3000, range 1-5000"/>

                                <CheckBox  Name="cbUalClassicAuditDataOnly" Grid.Row="2" Grid.Column="3" Grid.ColumnSpan="2" Margin="10,8,0,4" Content="-AuditDataOnly" FontWeight="Normal"/>

                                <TextBlock Grid.Row="7" Grid.Column="0" Grid.ColumnSpan="5" Margin="0,12,0,0" TextWrapping="Wrap" FontWeight="Normal"
                                           Text="Applies only when Get-UAL is selected. Dates come from Command Builder; when blank, MES uses its own defaults."/>
                            </Grid>
                        </Expander>

                        <Expander Header="Email  -  Get-Email / Get-Attachment / Show-Email" FontWeight="SemiBold" Margin="0,0,0,10" Padding="8" Background="#E8EFF6" BorderBrush="#B8C6D6" BorderThickness="1">
                            <Grid Name="gridEmailOpts" Margin="10,8,10,10">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="200"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <TextBlock Text="-InternetMessageId:"     Grid.Row="0" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtEmailInternetMessageId" Grid.Row="0" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="Required by Get-Email, Get-Attachment, Show-Email"/>

                                <TextBlock Text="-inputFile (Get-Email):" Grid.Row="1" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtEmailInputFile"       Grid.Row="1" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="Path to .txt with multiple InternetMessageIds"/>

                                <CheckBox  Name="cbEmailAttachment"        Grid.Row="2" Grid.Column="0" Grid.ColumnSpan="2" Margin="0,8,0,4" Content="-Attachment (Get-Email)" FontWeight="Normal"/>
                                <CheckBox  Name="cbEmailDownloadDuplicates" Grid.Row="3" Grid.Column="0" Grid.ColumnSpan="2" Margin="0,4,0,4" Content="-DownloadDuplicates (Get-Email)" FontWeight="Normal"/>

                                <TextBlock Grid.Row="4" Grid.Column="0" Grid.ColumnSpan="2" Margin="0,12,0,0" TextWrapping="Wrap" FontWeight="Normal"
                                           Text="-InternetMessageId is mandatory for Get-Attachment and Show-Email; Get-Email accepts it or -inputFile. If missing, those cmdlets are skipped and a warning shows."/>
                            </Grid>
                        </Expander>

                        <Expander Header="Mail Items Accessed  -  Get-Sessions / Get-MessageIDs" FontWeight="SemiBold" Margin="0,0,0,10" Padding="8" Background="#E8EFF6" BorderBrush="#B8C6D6" BorderThickness="1">
                            <Grid Name="gridMailItemsOpts" Margin="10,8,10,10">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="200"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <TextBlock Text="-IP:"                Grid.Row="0" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtMailItemsIp"       Grid.Row="0" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="Get-Sessions and Get-MessageIDs. SINGLE IP only - the module compares it exactly against ClientIPAddress; if multiple are entered only the first is used."/>

                                <TextBlock Text="-Sessions:"          Grid.Row="1" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtMailItemsSessions" Grid.Row="1" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="Get-MessageIDs only"/>

                                <TextBlock Text="-Download:"          Grid.Row="2" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <ComboBox  Name="cmbMailItemsDownload" Grid.Row="2" Grid.Column="1" Margin="0,4,0,4">
                                    <ComboBoxItem Content=""/>
                                    <ComboBoxItem Content="Yes"/>
                                    <ComboBoxItem Content="No"/>
                                </ComboBox>

                                <TextBlock Grid.Row="3" Grid.Column="0" Grid.ColumnSpan="2" Margin="0,12,0,0" TextWrapping="Wrap" FontWeight="Normal"
                                           Text="Switches for Get-Sessions and Get-MessageIDs."/>
                            </Grid>
                        </Expander>

                        <Expander Header="Entra Logs  -  Get-GraphEntraSignInLogs / Get-GraphEntraAuditLogs" FontWeight="SemiBold" Margin="0,0,0,10" Padding="8" Background="#E8EFF6" BorderBrush="#B8C6D6" BorderThickness="1">
                            <Grid Name="gridEntraOpts" Margin="10,8,10,10">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="240"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <TextBlock Text="-EventTypes (SignIn):"  Grid.Row="0" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtEntraEventTypes"      Grid.Row="0" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="Comma-separated. Values: All, interactiveUser, nonInteractiveUser, servicePrincipal, managedIdentity. Default: All"/>

                                <CheckBox  Name="cbEntraAuditAll" Grid.Row="1" Grid.Column="0" Grid.ColumnSpan="2" Margin="0,8,0,4" Content="-All (GraphEntraAuditLogs)" FontWeight="Normal"
                                           ToolTip="Match against userPrincipalNames AND targetResources"/>

                                <TextBlock Grid.Row="2" Grid.Column="0" Grid.ColumnSpan="2" Margin="0,12,0,0" TextWrapping="Wrap" FontWeight="Normal"
                                           Text="-EventTypes applies to Get-GraphEntraSignInLogs. -All applies to Get-GraphEntraAuditLogs."/>
                            </Grid>
                        </Expander>

                        <Expander Header="Identity  -  Get-MFA / Get-AllRoleActivity" FontWeight="SemiBold" Margin="0,0,0,10" Padding="8" Background="#E8EFF6" BorderBrush="#B8C6D6" BorderThickness="1">
                            <Grid Name="gridIdentityOpts" Margin="10,8,10,10">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <CheckBox  Name="cbMfaIncludePhone"      Grid.Row="0" Margin="0,4,0,4" Content="-IncludePhoneNumbers (Get-MFA)" FontWeight="Normal"/>
                                <CheckBox  Name="cbRolesIncludeEmpty"    Grid.Row="1" Margin="0,4,0,4" Content="-IncludeEmptyRoles (Get-AllRoleActivity)" FontWeight="Normal"/>

                                <TextBlock Grid.Row="2" Margin="0,12,0,0" TextWrapping="Wrap" FontWeight="Normal"
                                           Text="Optional flags for Get-MFA and Get-AllRoleActivity."/>
                            </Grid>
                        </Expander>

                        <Expander Header="Security  -  Get-SecureScore / Get-SecurityAlerts" FontWeight="SemiBold" Margin="0,0,0,10" Padding="8" Background="#E8EFF6" BorderBrush="#B8C6D6" BorderThickness="1">
                            <Grid Name="gridSecurityOpts" Margin="10,8,10,10">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="200"/>
                                    <ColumnDefinition Width="280"/>
                                    <ColumnDefinition Width="20"/>
                                    <ColumnDefinition Width="200"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <TextBlock Text="SecureScore -Category:"  Grid.Row="0" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <ComboBox  Name="cmbSecScoreCategory"      Grid.Row="0" Grid.Column="1" Margin="0,4,0,4">
                                    <ComboBoxItem Content=""/>
                                    <ComboBoxItem Content="All"/>
                                    <ComboBoxItem Content="Identity"/>
                                    <ComboBoxItem Content="Data"/>
                                    <ComboBoxItem Content="Device"/>
                                    <ComboBoxItem Content="Apps"/>
                                    <ComboBoxItem Content="Infrastructure"/>
                                </ComboBox>

                                <TextBlock Text="SecureScore -Service:"   Grid.Row="1" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"/>
                                <ComboBox  Name="cmbSecScoreService"       Grid.Row="1" Grid.Column="1" Margin="0,4,0,4">
                                    <ComboBoxItem Content=""/>
                                    <ComboBoxItem Content="All"/>
                                    <ComboBoxItem Content="Exchange"/>
                                    <ComboBoxItem Content="SharePoint"/>
                                    <ComboBoxItem Content="AAD"/>
                                </ComboBox>

                                <TextBlock Text="SecureScore -StatusFilter:" Grid.Row="2" Grid.Column="0" Margin="0,4,0,4" FontWeight="Normal"
                                           ToolTip="Leave blank to include all statuses."/>
                                <ComboBox  Name="cmbSecScoreStatus"        Grid.Row="2" Grid.Column="1" Margin="0,4,0,4"
                                           ToolTip="Leave blank to include all statuses.">
                                    <ComboBoxItem Content=""/>
                                    <ComboBoxItem Content="AtRisk"/>
                                    <ComboBoxItem Content="Partial"/>
                                    <ComboBoxItem Content="MeetsStandard"/>
                                    <ComboBoxItem Content="NotApplicable"/>
                                </ComboBox>

                                <TextBlock Text="SecurityAlerts -AlertId:" Grid.Row="0" Grid.Column="3" Margin="10,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtSecAlertId"            Grid.Row="0" Grid.Column="4" Margin="0,4,0,4"/>

                                <TextBlock Text="SecurityAlerts -DaysBack:" Grid.Row="1" Grid.Column="3" Margin="10,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtSecAlertDaysBack"      Grid.Row="1" Grid.Column="4" Margin="0,4,0,4"
                                           ToolTip="Default 90"/>

                                <TextBlock Text="SecurityAlerts -Filter:"  Grid.Row="2" Grid.Column="3" Margin="10,4,0,4" FontWeight="Normal"/>
                                <TextBox   Name="txtSecAlertFilter"        Grid.Row="2" Grid.Column="4" Margin="0,4,0,4"/>

                                <TextBlock Grid.Row="4" Grid.Column="0" Grid.ColumnSpan="5" Margin="0,12,0,0" TextWrapping="Wrap" FontWeight="Normal"
                                           Text="Options for Get-SecureScore and Get-SecurityAlerts."/>
                            </Grid>
                        </Expander>

                    </StackPanel>
                </ScrollViewer>
            </TabItem>

            <TabItem Header="Collection Report">
                <StackPanel Margin="12">
                    <TextBlock Text="Optional investigation metadata" FontSize="16" FontWeight="SemiBold"/>
                    <TextBlock Text="Case reference" Margin="0,12,0,4"/>
                    <TextBox Name="txtReportCase" MaxLength="200" Width="420" MaxWidth="420" HorizontalAlignment="Left" MinHeight="28"/>
                    <TextBlock Text="Examiner" Margin="0,12,0,4"/>
                    <TextBox Name="txtReportExaminer" MaxLength="200" Width="420" MaxWidth="420" HorizontalAlignment="Left" MinHeight="28"/>
                    <TextBlock Text="Each collection phase writes HTML and JSON summaries. Reports contain requested filters and investigation metadata; handle as sensitive case material. Raw exception messages are excluded. Reports do not certify evidence completeness or integrity." TextWrapping="Wrap" Margin="0,12,0,0"/>
                </StackPanel>
            </TabItem>
            <TabItem Header="Health Check">
                <DockPanel Margin="8">
                    <StackPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                        <TextBlock Text="Pre-collection readiness" FontSize="16" FontWeight="SemiBold"/>
                        <TextBlock Text="Local checks do not change tenant settings. Optional cloud checks use the selected certificate and read-only queries. The output test creates and removes a unique local probe file." TextWrapping="Wrap" Margin="0,4,0,8"/>
                        <StackPanel Orientation="Horizontal">
                            <CheckBox Name="cbHealthCloud" Content="Include Graph and Exchange Online checks" VerticalAlignment="Center" Margin="0,0,12,0"/>
                            <Button Name="btnHealthCheck" Style="{StaticResource PrimaryAction}" Content="Run Health Check" Width="150"/>
                        </StackPanel>
                        <TextBlock Name="txtHealthSummary" Text="Not checked" TextWrapping="Wrap" Margin="0,8,0,4"/>
                    </StackPanel>
                    <DataGrid Name="gridHealthResults" AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False" CanUserDeleteRows="False" HeadersVisibility="Column" ScrollViewer.VerticalScrollBarVisibility="Auto">
                        <DataGrid.Columns>
                            <DataGridTextColumn Header="Check" Binding="{Binding Check}" Width="180"/>
                            <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="110">
                                <DataGridTextColumn.ElementStyle>
                                    <Style TargetType="TextBlock">
                                        <Setter Property="FontWeight" Value="SemiBold"/>
                                        <Setter Property="Padding" Value="5,2"/>
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding Status}" Value="PASS"><Setter Property="Foreground" Value="#166534"/><Setter Property="Background" Value="#DCFCE7"/></DataTrigger>
                                            <DataTrigger Binding="{Binding Status}" Value="WARN"><Setter Property="Foreground" Value="#854D0E"/><Setter Property="Background" Value="#FEF3C7"/></DataTrigger>
                                            <DataTrigger Binding="{Binding Status}" Value="FAIL"><Setter Property="Foreground" Value="#991B1B"/><Setter Property="Background" Value="#FEE2E2"/></DataTrigger>
                                            <DataTrigger Binding="{Binding Status}" Value="UNVERIFIED"><Setter Property="Foreground" Value="#374151"/><Setter Property="Background" Value="#E5E7EB"/></DataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Detail" Binding="{Binding Detail}" Width="*"/>
                        </DataGrid.Columns>
                    </DataGrid>
                </DockPanel>
            </TabItem>

            <TabItem Header="M.E.G Setup">
                <Grid Margin="0,8,0,0">
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="250"/>
                        <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>

                    <GroupBox Header="Modules &amp; Scripts" Grid.Column="0" Margin="0,0,10,0">
                        <DockPanel>
                            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="6,6,6,4">
                                <Button Name="btnSetupSelectAll" Content="Select All" Width="100" Margin="0,0,6,0"/>
                                <Button Name="btnSetupSelectNone" Content="Select None" Width="100"/>
                            </StackPanel>
                            <ScrollViewer VerticalScrollBarVisibility="Auto">
                                <StackPanel Margin="6">
                                    <TextBlock Text="PowerShell Modules" FontWeight="SemiBold" Margin="0,4,0,4"/>
                                    <CheckBox Name="cbModExchangeOnline" Content="ExchangeOnlineManagement"/>
                                    <CheckBox Name="cbModGraph"          Content="Microsoft.Graph"/>
                                    <CheckBox Name="cbModGraphBeta"      Content="Microsoft.Graph.Beta"/>
                                    <CheckBox Name="cbModExtractor"      Content="Microsoft-Extractor-Suite"/>

                                </StackPanel>
                            </ScrollViewer>
                        </DockPanel>
                    </GroupBox>

                    <DockPanel Grid.Column="1">
                        <WrapPanel DockPanel.Dock="Top" Margin="0,6,6,6">
                            <Button Name="btnSetupCheck"     Content="Check for Updates"  Width="140" Margin="0,0,6,0"/>
                            <Button Name="btnSetupInstall"   Content="Install Selected"   Width="140" Margin="0,0,6,0"/>
                            <Button Name="btnSetupUpdate"    Content="Update Selected"    Width="140" Margin="0,0,6,0"/>
                            <Button Name="btnSetupUninstall" Content="Uninstall Selected" Width="140" Margin="0,0,6,0"/>
                        </WrapPanel>
                        <GroupBox DockPanel.Dock="Top" Header="Module status (last check)" Margin="0,0,0,6">
                            <DataGrid Name="gridSetupStatus" AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False" CanUserDeleteRows="False" HeadersVisibility="Column" MaxHeight="175" MinHeight="110">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Module" Binding="{Binding Name}" Width="*"/>
                                    <DataGridTextColumn Header="Installed" Binding="{Binding Installed}" Width="90"/>
                                    <DataGridTextColumn Header="Scope" Binding="{Binding Scope}" Width="85"/>
                                    <DataGridTextColumn Header="Latest" Binding="{Binding Latest}" Width="80"/>
                                    <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="135"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </GroupBox>
                        <GroupBox Header="Setup activity / diagnostics">
                            <TextBox Name="txtSetupCommands"
                                     Margin="6"
                                     AcceptsReturn="True"
                                     VerticalScrollBarVisibility="Auto"
                                     HorizontalScrollBarVisibility="Auto"
                                     TextWrapping="NoWrap"
                                     IsReadOnly="True"
                                     FontFamily="Consolas"/>
                        </GroupBox>
                    </DockPanel>
                </Grid>
            </TabItem>
            <TabItem Header="About">
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel Margin="16" MaxWidth="760" HorizontalAlignment="Left">
                        <TextBlock Text="M.E.G. - Microsoft Extractor GUI" FontSize="22" FontWeight="SemiBold"/>
                        <TextBlock Name="txtAboutVersion" Margin="0,4,0,12" Foreground="#287CA5"/>
                        <TextBlock Text="Windows front-end for Microsoft 365 incident response and forensic collection." TextWrapping="Wrap"/>
                        <TextBlock Text="Project and developer" FontWeight="SemiBold" Margin="0,16,0,4"/>
                        <TextBlock Text="Michael Waski (mwaski) - independent project." TextWrapping="Wrap"/>
                        <TextBlock Text="https://github.com/mwaski/Microsoft-Extractor-GUI" TextWrapping="Wrap"/>
                        <TextBlock Text="Collection engine" FontWeight="SemiBold" Margin="0,16,0,4"/>
                        <TextBlock Text="Microsoft-Extractor-Suite by Invictus-IR and its contributors. M.E.G. is an independent front-end, not an official Microsoft or Invictus-IR product." TextWrapping="Wrap"/>
                        <TextBlock Text="https://github.com/invictus-ir/Microsoft-Extractor-Suite" TextWrapping="Wrap"/>
                        <TextBlock Text="Important limitations" FontWeight="SemiBold" Margin="0,16,0,4"/>
                        <TextBlock Text="Automated checks do not establish live tenant compatibility, evidence completeness or source integrity. Review permissions and organizational authorization before setup. Builds are unsigned; verify the published software checksum." TextWrapping="Wrap"/>
                    </StackPanel>
                </ScrollViewer>
            </TabItem>
        </TabControl>

        <StackPanel Grid.Row="5" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
            <Button Name="btnInstall" Style="{StaticResource PrimaryAction}" Content="Install / Setup Tenant" Width="170" Margin="0,0,10,0"/>
            <Button Name="btnBuild" Style="{StaticResource PrimaryAction}" Content="Build Commands" Width="200" Margin="0,0,10,0"/>
            <Button Name="btnExecute" Style="{StaticResource PrimaryAction}" Content="Execute" Width="100" Margin="0,0,10,0"/>
            <Button Name="btnExit" Content="Exit" Width="80"/>
        </StackPanel>

        <StatusBar Grid.Row="6" Margin="0,8,0,0">
            <StatusBarItem>
                <TextBlock Name="txtStatus" Text="Ready"/>
            </StatusBarItem>
        </StatusBar>
    </Grid>
</Window>
'@

# ----------------------------------------
# Load XAML
# ----------------------------------------
$reader = New-Object System.Xml.XmlNodeReader $xaml
try {
    $window = [Windows.Markup.XamlReader]::Load($reader)
    $window.Title = "M.E.G. - Microsoft Extractor GUI v$script:MegVersion"
    $window.FindName('txtBrandVersion').Text = "v$script:MegVersion"
    $window.FindName('txtAboutVersion').Text = "Version $script:MegVersion"
}
catch {
    Write-Host "Failed to load XAML: $($_.Exception.Message)" -ForegroundColor Red
    throw
}

# Map every Name= node into the $controls hashtable
$controls = @{}
$xaml.SelectNodes("//*[@*[local-name()='Name']]") | ForEach-Object {
    $name = $_.GetAttribute('Name')
    $controls[$name] = $window.FindName($name)
}

# Clamp startup size to the work area so the window fits smaller displays
$workArea = [System.Windows.SystemParameters]::WorkArea
if ($window.Height -gt $workArea.Height) { $window.Height = [Math]::Max($window.MinHeight, $workArea.Height - 20) }
if ($window.Width -gt $workArea.Width)   { $window.Width  = [Math]::Max($window.MinWidth,  $workArea.Width  - 20) }

# UAL operations preset used by Quick UAL triage
$ualOperationsListText = '"Change user password.","Consent to application.","Disable-InboxRule","New-InboxRule","Reset user password.","Set-inboxrule","SignInEvent","UpdateInboxRules","UserLoggedIn","Add service principal.","Enable-InboxRule","Remove-InboxRule","UserLoginFailed","Add app role assignment grant to user.","Add app role assignment to service principal.","Add application.","Add delegated permission grant.","Add device.","Add group.","Add member to group.","Add member to role.","Add owner to group.","Add registered owner to device.","Add registered users to device.","Add user.","AddedToGroup","AppDeleted","AppInstalled","ApplicationInstallationCompleted","ApplicationInstallationStarted","AppUninstalled","AppUpgraded","AuditSearchCompleted","AuditSearchCreated","AuditSearchExportJobCompleted","AuditSearchExportJobCreated","BulkUpdate","Change user license.","Create","Delete application.","Delete device.","Delete group.","Delete user.","Disable account.","Enable-TransportRule","FileAccessed","FileCopied","FileDeleted","FileDeletedFirstStageRecycleBin","FileDownloaded","FileModified","FileMoved","FilePreviewed","FileRecycled","FileRenamed","FileRestored","FileSyncDownloadedFull","FileSyncUploadedFull","FolderCreated","FolderModified","FolderMoved","FolderRecycled","FolderRenamed","GATFRTokenIssue","HardDelete","MailItemsAccessed","MessageSent","MessageUpdated","MoveToDeletedItems","New-ComplianceSearch","New-Mailbox","New-TransportRule","PageViewed","Remove app role assignment from service principal.","Remove delegated permission grant.","Remove member from group.","Remove member from role.","Remove service principal.","Send","SendAs","SendOnBehalf","Set-Mailbox","SharingLinkUpdated","SharingLinkUsed","SoftDelete","Update","Update application - Certificates and secrets management","Update application.","Update device.","Update service principal.","Update StsRefreshTokenValidFrom Timestamp.","Update user.","UserSubmission","isThrottled"'

# Maps every EXO/Graph checkbox to the Get-* line it should emit.
# Order in each hashtable is preserved by [ordered].
$exoCommands = [ordered]@{
    cbMailboxAuditStatus = 'Get-MailboxAuditStatus'
    cbMailboxPermissions = 'Get-MailboxPermissions'
    cbMailboxRules       = 'Get-MailboxRules'
    cbShowMailboxRules   = 'Show-MailboxRules'
    cbAdminAuditLog      = 'Get-AdminAuditLog'
    cbMailboxAuditLog    = 'Get-MailboxAuditLog'
    cbUALClassic         = 'Get-UAL'
    cbSessions           = 'Get-Sessions'
    cbMessageIDs         = 'Get-MessageIDs'
    cbTransportRules     = 'Get-TransportRules'
    cbShowTransportRules = 'Show-TransportRules'
    cbMessageTrace       = 'Get-MessageTraceLog'
}

$graphCommands = [ordered]@{
    cbUsers             = 'Get-Users'
    cbAdminUsers        = 'Get-AdminUsers'
    cbMFA               = 'Get-MFA'
    cbRisky             = 'Get-RiskyDetections'
    cbRiskyUsers        = 'Get-RiskyUsers'
    cbAuth              = 'Get-OAuthPermissionsGraph'
    cbDevices           = 'Get-Devices'
    cbGroups            = 'Get-Groups'
    cbGroupMembers      = 'Get-GroupMembers'
    cbDynamicGroups     = 'Get-DynamicGroups'
    cbConditionalAccess = 'Get-ConditionalAccessPolicies'
    cbSecurityDefaults  = 'Get-EntraSecurityDefaults'
    cbSecureScore       = 'Get-SecureScore'
    cbSecurityAlerts    = 'Get-SecurityAlerts'
    cbAllRoleActivity   = 'Get-AllRoleActivity'
    cbPIMAssignments    = 'Get-PIMAssignments'
    cbLicenses          = 'Get-LicensesByUser'
    cbAllLicenses       = 'Get-Licenses'
    cbGraphAudit        = 'Get-GraphEntraAuditLogs'
    cbGraphSignin       = 'Get-GraphEntraSignInLogs'
    cbMailboxRulesGraph = 'Get-MailboxRulesGraph'
    # Get-Email/Get-Attachment/Show-Email call Invoke-MgGraphRequest (Graph, not EXO)
    cbEmail             = 'Get-Email'
    cbAttachment        = 'Get-Attachment'
    cbShowEmail         = 'Show-Email'
}

$setupItems = [ordered]@{
    cbModExchangeOnline    = @{ Type = 'Module'; Name = 'ExchangeOnlineManagement' }
    cbModGraph             = @{ Type = 'Module'; Name = 'Microsoft.Graph' }
    cbModGraphBeta         = @{ Type = 'Module'; Name = 'Microsoft.Graph.Beta' }
    cbModExtractor         = @{ Type = 'Module'; Name = 'Microsoft-Extractor-Suite' }
}

# ----------------------------------------
# Tenant discovery
# ----------------------------------------
function Get-TenantConfig {
    param([string]$Root)

    $result = @()
    if (-not (Test-Path -Path $Root)) { return $result }

    Get-ChildItem -Path $Root -Directory -ErrorAction SilentlyContinue | ForEach-Object {
        $folder = $_
        $cfg = Join-Path $folder.FullName 'Config\m365Config.json'
        if (Test-Path -Path $cfg) {
            try {
                $json = Get-Content -LiteralPath $cfg -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
                $required = 'AppId','TenantId','CertificateThumbprint','PrimaryDomain'
                $missing  = $required | Where-Object { -not $json.PSObject.Properties[$_] }
                $result += [pscustomobject]@{
                    FolderName            = $folder.Name
                    ConfigPath            = $cfg
                    AppId                 = $json.AppId
                    TenantId              = $json.TenantId
                    CertificateThumbprint = $json.CertificateThumbprint
                    PrimaryDomain         = $json.PrimaryDomain
                    MissingFields         = $missing
                }
            } catch {
                $result += [pscustomobject]@{
                    FolderName    = $folder.Name
                    ConfigPath    = $cfg
                    ParseError    = $_.Exception.Message
                    MissingFields = @('*** PARSE ERROR ***')
                }
            }
        }
    }
    $result
}

function Set-Status {
    param([string]$Text)
    $controls.txtStatus.Text = if ([string]::IsNullOrEmpty($Text)) { 'Ready' } else { $Text }
}

function Update-TenantButtonState {
    if ($script:AsyncJob) { return }   # async completion re-calls this once the job finishes
    $hasTenant = ($controls.cmbTenant.SelectedIndex -ge 0)
    foreach ($name in @('btnTestUal', 'btnUninstall', 'btnBuild', 'btnExecute', 'btnHealthCheck')) {
        if ($controls[$name]) { $controls[$name].IsEnabled = $hasTenant }
    }
}

# Per-Cmdlet Options panels stay greyed out until at least one of their cmdlets is selected
$script:expanderDeps = @{
    gridUalClassicOpts = @('cbUALClassic')
    gridEmailOpts      = @('cbEmail', 'cbAttachment', 'cbShowEmail')
    gridMailItemsOpts  = @('cbSessions', 'cbMessageIDs')
    gridEntraOpts      = @('cbGraphSignin', 'cbGraphAudit')
    gridIdentityOpts   = @('cbMFA', 'cbAllRoleActivity')
    gridSecurityOpts   = @('cbSecureScore', 'cbSecurityAlerts')
}

function Update-ExpanderState {
    foreach ($gridName in $script:expanderDeps.Keys) {
        $enabled = $false
        foreach ($cbName in $script:expanderDeps[$gridName]) {
            if ($controls[$cbName] -and $controls[$cbName].IsChecked) { $enabled = $true; break }
        }
        if ($controls[$gridName]) { $controls[$gridName].IsEnabled = $enabled }
    }
}

# "Pull all UAL" overrides Last N days and Start/End dates - grey them out so the
# precedence is visible instead of surprising
function Update-UalRangeFieldState {
    $pullAll = [bool]$controls.cbUalAll.IsChecked
    foreach ($name in @('txtUalDaysBack', 'dpUalStart', 'dpUalEnd')) {
        if ($controls[$name]) { $controls[$name].IsEnabled = -not $pullAll }
    }
}

function Update-TenantList {
    $controls.cmbTenant.Items.Clear()
    $script:tenantConfigs = @(Get-TenantConfig -Root $ConfigRoot)

    if ($script:tenantConfigs.Count -eq 0) {
        $controls.txtErrors.Text = 'No existing tenants found. Click Install / Setup Tenant to create a new tenant.'
        $controls.txtWarnings.Text = ''
        $controls.txtDomain.Text = ''
        $controls.txtTenantId.Text = ''
        $controls.txtAppId.Text = ''
        $controls.txtThumbprint.Text = ''
        $controls.txtOutputDir.Text = ''
        $controls.cmbTenant.SelectedIndex = -1
        Update-TenantButtonState
        return
    }

    foreach ($t in $script:tenantConfigs) {
        $label = if ($t.PrimaryDomain) { $t.PrimaryDomain } else { $t.FolderName }
        [void]$controls.cmbTenant.Items.Add($label)
    }
    $controls.cmbTenant.SelectedIndex = 0
    $controls.txtErrors.Text = ''
    Update-TenantButtonState
}

function Set-TenantField {
    $controls.gridHealthResults.ItemsSource = $null
    $controls.txtHealthSummary.Text = 'Not checked for current selection.'
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtDomain.Text     = ''
        $controls.txtTenantId.Text   = ''
        $controls.txtAppId.Text      = ''
        $controls.txtThumbprint.Text = ''
        $controls.txtOutputDir.Text  = ''
        $controls.txtErrors.Text     = ''
        $controls.txtWarnings.Text   = ''
        Update-TenantButtonState
        return
    }
    $t = $script:tenantConfigs[$idx]

    $controls.txtDomain.Text     = [string]$t.PrimaryDomain
    $controls.txtTenantId.Text   = [string]$t.TenantId
    $controls.txtAppId.Text      = [string]$t.AppId
    $controls.txtThumbprint.Text = [string]$t.CertificateThumbprint
    $controls.txtOutputDir.Text  = Join-Path $ConfigRoot (Join-Path $t.FolderName 'Logs')

    $errs = @()
    $warns = @()
    if ($t.ParseError)               { $errs += "Failed to parse $($t.ConfigPath): $($t.ParseError)" }
    if ($t.MissingFields)             { $errs += "Missing fields in config: $($t.MissingFields -join ', ')" }
    if (-not $t.CertificateThumbprint){ $warns += 'No certificate thumbprint in config.' }

    $controls.txtErrors.Text   = ($errs -join [Environment]::NewLine)
    $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
    Update-TenantButtonState
}

# Offline health helpers. No tenant mutations or automatic repairs.
function ConvertTo-MegHealthRow {
    param([string]$Check, [ValidateSet('PASS','WARN','FAIL','UNVERIFIED')][string]$Status, [string]$Detail)
    [pscustomobject]@{ Check = $Check; Status = $Status; Detail = $Detail }
}

function Get-MegHealthSummary {
    param([object[]]$Rows)
    $counts = @{ PASS = 0; WARN = 0; FAIL = 0; UNVERIFIED = 0 }
    foreach ($row in $Rows) { $counts[$row.Status]++ }
    $overall = if ($counts.FAIL) { 'FAIL' } elseif ($counts.UNVERIFIED -or -not $Rows.Count) { 'UNVERIFIED' } elseif ($counts.WARN) { 'WARN' } else { 'PASS' }
    [pscustomobject]@{ Overall = $overall; Pass = $counts.PASS; Warn = $counts.WARN; Fail = $counts.FAIL; Unverified = $counts.UNVERIFIED }
}

function Test-MegHealthIdentity {
    param([object]$Config)
    $app = [guid]::Empty
    $tenant = [guid]::Empty
    if (-not $Config -or $Config.ParseError -or $Config.MissingFields -or
        -not [guid]::TryParse([string]$Config.AppId, [ref]$app) -or $app -eq [guid]::Empty -or
        -not [guid]::TryParse([string]$Config.TenantId, [ref]$tenant) -or $tenant -eq [guid]::Empty -or
        [string]$Config.CertificateThumbprint -notmatch '\A[0-9A-Fa-f]{40}\z' -or
        [string]$Config.PrimaryDomain -notmatch '\A(?=.{1,253}\z)(?:[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?\.)+[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?\z') {
        return (ConvertTo-MegHealthRow -Check 'Tenant configuration' -Status 'FAIL' -Detail 'Invalid configuration, missing field, GUID, thumbprint or domain.')
    }
    ConvertTo-MegHealthRow -Check 'Tenant configuration' -Status 'PASS' -Detail 'Required configuration values have valid syntax; cloud identity is a separate check.'
}

function Get-MegCertificateHealth {
    param([string]$Thumbprint, [datetime]$Now = [datetime]::UtcNow,
        [scriptblock]$FindCertificate = { param($Id) Get-Item -LiteralPath ("Cert:\CurrentUser\My\" + $Id) -ErrorAction Stop })
    if ($Thumbprint -notmatch '\A[0-9A-Fa-f]{40}\z') {
        ConvertTo-MegHealthRow -Check 'Local certificate' -Status 'UNVERIFIED' -Detail 'Invalid thumbprint; lookup skipped.'
        return
    }
    try { $cert = & $FindCertificate $Thumbprint }
    catch [System.Management.Automation.ItemNotFoundException] { ConvertTo-MegHealthRow -Check 'Local certificate' -Status 'FAIL' -Detail 'Certificate not found in CurrentUser\My.'; return }
    catch { ConvertTo-MegHealthRow -Check 'Local certificate' -Status 'UNVERIFIED' -Detail 'Certificate store could not be read.'; return }
    if (-not $cert -or $cert.Thumbprint -ne $Thumbprint) { ConvertTo-MegHealthRow -Check 'Local certificate' -Status 'FAIL' -Detail 'Expected certificate not found.'; return }
    ConvertTo-MegHealthRow -Check 'Local certificate' -Status 'PASS' -Detail 'Matching certificate found in CurrentUser\My.'
    if ($cert.HasPrivateKey) { ConvertTo-MegHealthRow -Check 'Private key' -Status 'PASS' -Detail 'Private key association present; actual signing is tested by authentication.' }
    else { ConvertTo-MegHealthRow -Check 'Private key' -Status 'FAIL' -Detail 'No associated private key.' }
    if (-not $cert.NotBefore -or -not $cert.NotAfter) { ConvertTo-MegHealthRow -Check 'Certificate validity' -Status 'UNVERIFIED' -Detail 'Validity dates unavailable.'; return }
    $start = ([datetime]$cert.NotBefore).ToUniversalTime()
    $end = ([datetime]$cert.NotAfter).ToUniversalTime()
    if ($Now.ToUniversalTime() -lt $start -or $Now.ToUniversalTime() -ge $end) { ConvertTo-MegHealthRow -Check 'Certificate validity' -Status 'FAIL' -Detail 'Certificate is expired or not yet valid.' }
    elseif (($end - $Now.ToUniversalTime()).TotalDays -le 30) { ConvertTo-MegHealthRow -Check 'Certificate validity' -Status 'WARN' -Detail ('Expires within 30 days: ' + $end.ToString('u')) }
    else { ConvertTo-MegHealthRow -Check 'Certificate validity' -Status 'PASS' -Detail ('Expires: ' + $end.ToString('u')) }
}

function Get-MegOutputHealth {
    param([string]$Path, [long]$MinimumFreeBytes = 1GB)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not [IO.Path]::IsPathRooted($Path)) {
        ConvertTo-MegHealthRow -Check 'Output directory' -Status 'FAIL' -Detail 'Specify an absolute existing filesystem directory.'
        ConvertTo-MegHealthRow -Check 'Disk space' -Status 'UNVERIFIED' -Detail 'Output path invalid.'
        return
    }
    try {
        $dir = Get-Item -LiteralPath $Path -ErrorAction Stop
        if (-not $dir.PSIsContainer -or $dir.PSProvider.Name -ne 'FileSystem') { throw 'Not a filesystem directory.' }
    }
    catch {
        ConvertTo-MegHealthRow -Check 'Output directory' -Status 'FAIL' -Detail 'Existing filesystem directory could not be accessed.'
        ConvertTo-MegHealthRow -Check 'Disk space' -Status 'UNVERIFIED' -Detail 'Output path unavailable.'
        return
    }
    $probe = Join-Path $dir.FullName ('.meg-health-' + [guid]::NewGuid().ToString('N') + '.tmp')
    $created = $false
    $writeOK = $false
    $cleanupOK = $true
    try {
        $stream = [IO.File]::Open($probe, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        $created = $true
        try { $stream.WriteByte(0); $stream.Flush(); $writeOK = $true } finally { $stream.Dispose() }
    }
    catch { $writeOK = $false }
    finally {
        if ($created) {
            try { [IO.File]::Delete($probe) } catch { $cleanupOK = $false }
        }
    }
    if (-not $cleanupOK) { ConvertTo-MegHealthRow -Check 'Output directory' -Status 'FAIL' -Detail ('Probe cleanup failed; review this file: ' + $probe) }
    elseif ($writeOK) { ConvertTo-MegHealthRow -Check 'Output directory' -Status 'PASS' -Detail 'Unique write probe created and removed.' }
    else { ConvertTo-MegHealthRow -Check 'Output directory' -Status 'FAIL' -Detail 'Write probe failed.' }
    try {
        $root = [IO.Path]::GetPathRoot($dir.FullName)
        if ($root.StartsWith('\\')) { throw 'Network capacity unavailable.' }
        $drive = New-Object System.IO.DriveInfo -ArgumentList $root
        $free = $drive.AvailableFreeSpace
        $status = if ($free -lt $MinimumFreeBytes) { 'WARN' } else { 'PASS' }
        ConvertTo-MegHealthRow -Check 'Disk space' -Status $status -Detail ('{0:N2} GiB available; 1 GiB default warning threshold, not an evidence-size estimate.' -f ($free / 1GB))
    }
    catch { ConvertTo-MegHealthRow -Check 'Disk space' -Status 'UNVERIFIED' -Detail 'Free space could not be determined for this destination.' }
}

function Get-MegPermissionHealth {
    param([object]$Report)
    if (-not $Report -or -not $Report.IdentityVerified) { return (ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Application identity or manifest could not be read.') }
    $bad = @($Report.Permissions | Where-Object { $_.Manifest -eq 'Missing' -or $_.Definition -in @('DisabledOrWrongType','NotFoundOrAmbiguous') -or $_.Consent -eq 'Missing' })
    if ($bad.Count -or $Report.ExchangeAdministrator -eq 'Missing') {
        return (ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'FAIL' -Detail ('Confirmed missing or invalid expected grants/definitions or Exchange Administrator membership; {0}/{1} verified.' -f $Report.Verified,$Report.Expected))
    }
    if ($Report.Status -ne 'Verified' -or -not $Report.AssignmentReadComplete -or $Report.Expected -le 0 -or $Report.Verified -ne $Report.Expected -or @($Report.Permissions).Count -ne $Report.Expected -or $Report.ExchangeAdministrator -ne 'Assigned' -or @($Report.Permissions | Where-Object { $_.Manifest -ne 'Present' -or $_.Definition -ne 'Valid' -or $_.Consent -ne 'Granted' }).Count) { return (ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail ('Read-back incomplete: {0}/{1} expected entries verified.' -f $Report.Verified,$Report.Expected)) }
    if (@($Report.ExtraAssignments).Count) { return (ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'WARN' -Detail 'Expected grants verified; additional assignments detected on checked resources.') }
    ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'PASS' -Detail 'Expected manifest, consent and role membership verified; individual collection authorization not guaranteed.'
}

function Get-MegHealthReadbackDefinition {
    param([string]$InstallerText)
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseInput($InstallerText, [ref]$tokens, [ref]$errors)
    if ($errors.Count) { throw 'Installer definitions cannot be parsed.' }
    $definitions = @{}
    foreach ($name in 'Get-MegGraphPage','Test-MegPermissionReadback') {
        $nodes = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false))
        if ($nodes.Count -ne 1) { throw 'Expected exactly one read-only verifier definition.' }
        $definitions[$name] = $nodes[0].Body.Extent.Text.Trim().Substring(1, $nodes[0].Body.Extent.Text.Trim().Length - 2)
    }
    $values = @{}
    foreach ($name in 'graphResourceAppId','exchangeResourceAppId','graphPermissions','exchangePermissions') {
        $nodes = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq ('$script:' + $name) }, $false))
        if ($nodes.Count -ne 1) { throw 'Expected exactly one permission declaration.' }
        # Parse only the known literal grammar. Never evaluate installer statements.
        $literalText = $nodes[0].Right.Extent.Text.Trim()
        if ($name -like '*ResourceAppId') {
            if ($literalText -notmatch '\A"([0-9a-fA-F-]{36})"\z') { throw 'Invalid resource identifier declaration.' }
            $values[$name] = ([guid]$Matches[1]).ToString()
        }
        else {
            if ($literalText -notmatch '\A@\(([\s\S]*)\)\z') { throw 'Invalid permission array declaration.' }
            $body = $Matches[1]
            $entries = @()
            foreach ($line in ($body -split '\r?\n')) {
                if ([string]::IsNullOrWhiteSpace($line)) { continue }
                if ($line -notmatch '^\s*@\{\s*id\s*=\s*"([0-9a-fA-F-]{36})";\s*type\s*=\s*"Role"\s*\}\s*,?\s*(?:#.*)?$') { throw 'Unexpected permission declaration syntax.' }
                $entries += @{ id = ([guid]$Matches[1]).ToString(); type = 'Role' }
            }
            if (-not $entries.Count) { throw 'Empty permission declaration.' }
            $values[$name] = $entries
        }
    }
    @{ Definitions = $definitions; Resources = @(
        @{ Label = 'Graph'; AppId = $values.graphResourceAppId; Permissions = @($values.graphPermissions) },
        @{ Label = 'Exchange'; AppId = $values.exchangeResourceAppId; Permissions = @($values.exchangePermissions) }
    ) }
}

# ----------------------------------------
# Command generation
# ----------------------------------------
function Get-SelectedCommand {
    param([System.Collections.Specialized.OrderedDictionary]$Map)
    $out = @()
    foreach ($key in $Map.Keys) {
        if ($controls[$key] -and $controls[$key].IsChecked) {
            $out += $Map[$key]
        }
    }
    $out
}

# Splits free-form multi-value input (commas, semicolons, or whitespace) into clean
# values. -CommaOnly keeps whitespace inside values (operation names contain spaces).
# Quote characters are stripped: users paste PowerShell-style "a","b" syntax into the
# boxes, and the leftover quotes break parameter binding in the generated commands.
function Split-MultiValue {
    param(
        [string]$Raw,
        [switch]$CommaOnly
    )
    $pattern = if ($CommaOnly) { '[,;]+' } else { '[\s,;]+' }
    # Unary comma: a one-element array otherwise unrolls to a bare string on return,
    # and callers that index [0] would get the first character
    ,@($Raw -split $pattern | ForEach-Object { ($_ -replace '["'']', '').Trim() } | Where-Object { $_ })
}

# Graph filters internetMessageId with an exact 'eq' match and the stored value keeps
# its RFC 2822 angle brackets - without <> the query silently matches nothing
function Format-InternetMessageId {
    param([string]$Raw)
    $id = $Raw.Trim().Trim('<', '>').Trim()
    if (-not $id) { return '' }
    "<$id>"
}

# One quoted comma-separated string: "a@x.com,b@x.com"
# Encode text as PowerShell data, never as executable syntax. PowerShell also
# recognizes typographic quotation marks as delimiters; double those too.
function Format-MegLiteral {
    param([AllowEmptyString()][string]$Value)
    return "'" + ($Value -replace "['\u2018\u2019\u201A\u201B]", '$0$0') + "'"
}

function ConvertTo-MegPositiveInteger {
    param([string]$Value)
    $number = 0
    if (-not [int]::TryParse($Value, [ref]$number) -or $number -le 0) {
        throw 'Collection numeric parameter must be a positive 32-bit integer.'
    }
    return $number.ToString([System.Globalization.CultureInfo]::InvariantCulture)
}

function Format-MegProcessPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or $Path -match '["\x00-\x1F]' -or $Path.EndsWith('\')) {
        throw 'Invalid temporary script path.'
    }
    return '"' + $Path + '"'
}

function Format-CommaString {
    param([string[]]$Values)
    Format-MegLiteral ($Values -join ',')
}

# PowerShell array literal: "a@x.com","b@x.com"
function Format-PsArray {
    param([string[]]$Values)
    ($Values | ForEach-Object { Format-MegLiteral $_ }) -join ','
}

# How each cmdlet's -UserIds parameter accepts multiple values (verified against
# Microsoft-Extractor-Suite 4.1.0 source):
#   CommaString - string or array parameter; MES 4.1.0 mailbox rules, permissions and message trace explicitly split commas internally
#   Array       - [string[]] param with no internal split; each element lands in a
#                 Graph 'eq' filter, so a comma-joined string silently matches nothing
#   Single      - one value only; Get-CommandText fans out one command per user
$script:cmdletUserIdsFormat = @{
    'Get-UAL'                  = 'CommaString'
    'Get-AdminAuditLog'        = 'CommaString'
    'Get-MailboxAuditLog'      = 'CommaString'
    'Get-Devices'              = 'CommaString'
    'Get-Sessions'             = 'CommaString'
    'Get-MailboxRules'         = 'CommaString'
    'Get-MailboxPermissions'   = 'CommaString'
    'Get-MessageTraceLog'      = 'CommaString'
    'Get-MailboxAuditStatus'   = 'Array'
    'Get-UALGraph'             = 'Array'
    'Get-QuickUALOperations'   = 'Array'
    'Get-MFA'                  = 'Array'
    'Get-RiskyUsers'           = 'Array'
    'Get-RiskyDetections'      = 'Array'
    'Get-GraphEntraSignInLogs' = 'Array'
    'Get-GraphEntraAuditLogs'  = 'Array'
    'Get-Users'                = 'Single'
    'Get-Email'                = 'Single'
    'Get-Attachment'           = 'Single'
    'Show-Email'               = 'Single'
    'Get-MailboxRulesGraph'    = 'Single'
}

$script:cmdletCapabilities = @{
    'Get-MailboxAuditStatus'        = @('Encoding','LogLevel','UserIds')
    'Get-MailboxPermissions'        = @('Encoding','LogLevel','UserIds')
    'Get-MailboxRules'              = @('Encoding','LogLevel','UserIds')
    'Show-MailboxRules'             = @()
    'Get-TransportRules'            = @('Encoding','LogLevel')
    'Show-TransportRules'           = @()
    'Get-MessageTraceLog'           = @('Encoding','LogLevel','UserIds')
    'Get-AdminAuditLog'             = @('Encoding','LogLevel','Output','MergeOutput','UserIds')
    'Get-MailboxAuditLog'           = @('Encoding','LogLevel','Output','MergeOutput','UserIds')
    'Get-UAL'                       = @('Encoding','LogLevel','Output','MergeOutput','UserIds')
    'Get-Email'                     = @('LogLevel','UserIds')
    'Get-Attachment'                = @('LogLevel','UserIds')
    'Show-Email'                    = @('LogLevel','UserIds')
    'Get-Sessions'                  = @('Encoding','LogLevel','UserIds')
    'Get-MessageIDs'                = @('Encoding','LogLevel')
    'Get-ConditionalAccessPolicies' = @('Encoding','LogLevel')
    'Get-RiskyDetections'           = @('Encoding','LogLevel','UserIds')
    'Get-RiskyUsers'                = @('Encoding','LogLevel','UserIds')
    'Get-Users'                     = @('Encoding','LogLevel','UserIds')
    'Get-AdminUsers'                = @('Encoding','LogLevel')
    'Get-MFA'                       = @('Encoding','LogLevel','UserIds')
    'Get-Devices'                   = @('Encoding','LogLevel','Output','UserIds')
    'Get-Groups'                    = @('Encoding','LogLevel')
    'Get-GroupMembers'              = @('Encoding','LogLevel')
    'Get-DynamicGroups'             = @('Encoding','LogLevel')
    'Get-EntraSecurityDefaults'     = @('LogLevel')
    'Get-SecureScore'               = @('Encoding','LogLevel')
    'Get-SecurityAlerts'            = @('Encoding','LogLevel')
    'Get-AllRoleActivity'           = @('Encoding','LogLevel')
    'Get-PIMAssignments'            = @('Encoding','LogLevel')
    'Get-Licenses'                  = @('LogLevel')
    'Get-LicensesByUser'            = @('LogLevel')
    'Get-OAuthPermissionsGraph'     = @('Encoding','LogLevel')
    'Get-GraphEntraAuditLogs'       = @('Encoding','LogLevel','MergeOutput','UserIds')
    'Get-GraphEntraSignInLogs'      = @('Encoding','LogLevel','Output','MergeOutput','UserIds')
    'Get-MailboxRulesGraph'         = @('Encoding','LogLevel','UserIds')
    'Get-UALGraph'                  = @('Encoding','LogLevel','Output','UserIds')
    'Get-QuickUALOperations'        = @('LogLevel','Output','UserIds')
}

$script:cmdletUnsupportedOutputs = @{
    'Get-GraphEntraSignInLogs' = @('CSV')
}

function Get-GlobalFlag {
    param(
        [string]$Cmdlet,
        [string[]]$SkipCaps = @()
    )

    $caps = $script:cmdletCapabilities[$Cmdlet]
    if (-not $caps) { return '' }

    $sb = New-Object System.Text.StringBuilder

    if ($caps -contains 'UserIds' -and $SkipCaps -notcontains 'UserIds' -and $controls.txtGlobalUserId.Text) {
        $users = Split-MultiValue $controls.txtGlobalUserId.Text
        if ($users.Count -gt 0) {
            switch ($script:cmdletUserIdsFormat[$Cmdlet]) {
                'Array'       { [void]$sb.Append(" -UserIds $(Format-PsArray $users)") }
                'Single'      {
                    # Multiple users are fanned out per-command by Get-CommandText
                    if ($users.Count -eq 1) { [void]$sb.Append(" -UserIds $(Format-MegLiteral ($users[0]))") }
                }
                default       { [void]$sb.Append(" -UserIds $(Format-CommaString $users)") }
            }
        }
    }
    if ($caps -contains 'Output') {
        $output = if ($controls.cmbGlobalOutput.SelectedItem) { $controls.cmbGlobalOutput.SelectedItem.Content } else { '' }
        $unsupported = $script:cmdletUnsupportedOutputs[$Cmdlet]
        if ($output -and -not ($unsupported -and ($unsupported -contains $output))) {
            [void]$sb.Append(" -Output $(Format-MegLiteral $output)")
        }
    }
    if ($caps -contains 'Encoding') {
        $encodingRaw = if ($controls.cmbGlobalEncoding.SelectedItem) { $controls.cmbGlobalEncoding.SelectedItem.Content } else { $controls.cmbGlobalEncoding.Text }
        $encoding = @(Split-MultiValue $encodingRaw) | Select-Object -First 1
        if ($encoding) { [void]$sb.Append(" -Encoding $(Format-MegLiteral $encoding)") }
    }
    if ($caps -contains 'LogLevel') {
        $logLevel = if ($controls.cmbGlobalLogLevel.SelectedItem) { $controls.cmbGlobalLogLevel.SelectedItem.Content } else { '' }
        if ($logLevel) { [void]$sb.Append(" -LogLevel $(Format-MegLiteral $logLevel)") }
    }
    if ($caps -contains 'MergeOutput' -and $controls.cbGlobalMergeOutput.IsChecked) {
        [void]$sb.Append(' -MergeOutput')
    }

    $sb.ToString()
}

function ConvertTo-MegUalInterval {
    param([string]$Value)
    $number = [decimal]0
    if ($Value -notmatch '^\s*[0-9]+(?:\.[0-9]+)?\s*
    param([string]$Cmdlet)

    $sb = New-Object System.Text.StringBuilder

    switch ($Cmdlet) {
        'Get-UAL' {
            $g = $controls.cmbUalClassicGroup.SelectedItem
            if ($g -and $g.Content) { [void]$sb.Append(" -Group $(Format-MegLiteral ($g.Content))") }
            $recordTypes = Split-MultiValue $controls.txtUalClassicRecordType.Text
            if ($recordTypes.Count -gt 0)                 { [void]$sb.Append(" -RecordType $(Format-PsArray $recordTypes)") }
            $operations = Split-MultiValue $controls.txtUalClassicOperation.Text -CommaOnly
            if ($operations.Count -gt 0)                  { [void]$sb.Append(" -Operations $(Format-PsArray $operations)") }
            if ($controls.txtUalClassicIp.Text)           { [void]$sb.Append(" -IPAddresses $(Format-MegLiteral ($controls.txtUalClassicIp.Text))") }
            if ($controls.txtUalClassicObjectIds.Text)    { [void]$sb.Append(" -ObjectIDs $(Format-MegLiteral ($controls.txtUalClassicObjectIds.Text))") }
            if ($controls.txtUalClassicInterval.Text)     { [void]$sb.Append(" -Interval $(ConvertTo-MegUalInterval ($controls.txtUalClassicInterval.Text))") }
            if ($controls.txtUalClassicTargetEvents.Text) { [void]$sb.Append(" -TargetEventsPerWindow $(ConvertTo-MegUalResultLimit ($controls.txtUalClassicTargetEvents.Text))") }
            if ($controls.cbUalClassicAuditDataOnly.IsChecked) { [void]$sb.Append(' -AuditDataOnly') }
        }
        'Get-Email' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid)                                    { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
            if ($controls.txtEmailInputFile.Text)         { [void]$sb.Append(" -inputFile $(Format-MegLiteral ($controls.txtEmailInputFile.Text))") }
            if ($controls.cbEmailAttachment.IsChecked)        { [void]$sb.Append(' -Attachment') }
            if ($controls.cbEmailDownloadDuplicates.IsChecked){ [void]$sb.Append(' -DownloadDuplicates') }
        }
        'Get-Attachment' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid) { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
        }
        'Show-Email' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid) { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
        }
        'Get-Sessions' {
            # Module compares -IP with -eq against ClientIPAddress: single IP only
            $ips = Split-MultiValue $controls.txtMailItemsIp.Text
            if ($ips.Count -gt 0) { [void]$sb.Append(" -IP $(Format-MegLiteral ($ips[0]))") }
        }
        'Get-MessageIDs' {
            $ips = Split-MultiValue $controls.txtMailItemsIp.Text
            if ($ips.Count -gt 0)                    { [void]$sb.Append(" -IP $(Format-MegLiteral ($ips[0]))") }
            if ($controls.txtMailItemsSessions.Text) { [void]$sb.Append(" -Sessions $(Format-MegLiteral ($controls.txtMailItemsSessions.Text))") }
            $d = $controls.cmbMailItemsDownload.SelectedItem
            if ($d -and $d.Content -eq 'Yes') { [void]$sb.Append(' -Download') }
        }
        'Get-GraphEntraSignInLogs' {
            $eventTypes = Split-MultiValue $controls.txtEntraEventTypes.Text
            if ($eventTypes.Count -gt 0) { [void]$sb.Append(" -EventTypes $(Format-PsArray $eventTypes)") }
        }
        'Get-GraphEntraAuditLogs' {
            if ($controls.cbEntraAuditAll.IsChecked) { [void]$sb.Append(' -All') }
        }
        'Get-MFA' {
            if ($controls.cbMfaIncludePhone.IsChecked) { [void]$sb.Append(' -IncludePhoneNumbers') }
        }
        'Get-AllRoleActivity' {
            if ($controls.cbRolesIncludeEmpty.IsChecked) { [void]$sb.Append(' -IncludeEmptyRoles') }
        }
        'Get-SecureScore' {
            $c = $controls.cmbSecScoreCategory.SelectedItem; if ($c -and $c.Content) { [void]$sb.Append(" -Category $(Format-MegLiteral ($c.Content))") }
            $s = $controls.cmbSecScoreService.SelectedItem;  if ($s -and $s.Content) { [void]$sb.Append(" -Service $(Format-MegLiteral ($s.Content))") }
            $f = $controls.cmbSecScoreStatus.SelectedItem;   if ($f -and $f.Content) { [void]$sb.Append(" -StatusFilter $(Format-MegLiteral ($f.Content))") }
        }
        'Get-SecurityAlerts' {
            if ($controls.txtSecAlertId.Text)       { [void]$sb.Append(" -AlertId $(Format-MegLiteral ($controls.txtSecAlertId.Text))") }
            if ($controls.txtSecAlertDaysBack.Text) { [void]$sb.Append(" -DaysBack $(ConvertTo-MegPositiveInteger ($controls.txtSecAlertDaysBack.Text))") }
            if ($controls.txtSecAlertFilter.Text)   { [void]$sb.Append(" -Filter $(Format-MegLiteral ($controls.txtSecAlertFilter.Text))") }
        }
    }

    $sb.ToString()
}

function Test-CmdletPrerequisite {
    param([string]$Cmdlet)

    switch ($Cmdlet) {
        { $_ -in 'Get-Email', 'Get-Attachment', 'Show-Email' } {
            # Match what Get-CmdletOwnFlag will actually emit, not the raw textbox
            $imidSet = [bool](Format-InternetMessageId $controls.txtEmailInternetMessageId.Text)
            if ($Cmdlet -eq 'Get-Email') {
                # -inputFile is a Get-Email-only alternative to -InternetMessageId
                if (-not $imidSet -and -not $controls.txtEmailInputFile.Text.Trim()) { return "$Cmdlet skipped - set -InternetMessageId or -inputFile on the Email Options tab." }
            }
            elseif (-not $imidSet) { return "$Cmdlet skipped - set -InternetMessageId on the Email Options tab." }
            if ((Split-MultiValue $controls.txtGlobalUserId.Text).Count -eq 0) { return "$Cmdlet skipped - the module requires -UserIds; set the Global Options -UserIds field." }
        }
    }
    return $null
}

function Get-UalOptionFlag {
    $sb = New-Object System.Text.StringBuilder

    # [string[]] parameters on Get-UALGraph - must be PS arrays, not comma-joined strings
    $arrayInputs = @(
        @{ Param = 'IpAddress';  Ctl = 'txtUalIp' }
        @{ Param = 'RecordType'; Ctl = 'txtUalRecordType' }
        @{ Param = 'ObjectIDs';  Ctl = 'txtUalObjectId' }
    )
    foreach ($i in $arrayInputs) {
        $vals = Split-MultiValue $controls[$i.Ctl].Text
        if ($vals.Count -gt 0) { [void]$sb.Append(" -$($i.Param) $(Format-PsArray $vals)") }
    }

    # [string] parameters - single value
    $stringInputs = @(
        @{ Param = 'Service';     Ctl = 'txtUalService' }
        @{ Param = 'Keyword';     Ctl = 'txtUalKeyword' }
    )
    foreach ($i in $stringInputs) {
        $val = $controls[$i.Ctl].Text
        if ($val) { [void]$sb.Append(" -$($i.Param) $(Format-MegLiteral $val)") }
    }

    $maxEvents = $controls.txtUalMaxEvents.Text
    if ($controls.cbUalSplitFiles.IsChecked -and $maxEvents) { [void]$sb.Append(" -MaxEventsPerFile $(ConvertTo-MegPositiveInteger $maxEvents)") }

    if ($controls.cbUalSplitFiles.IsChecked) { [void]$sb.Append(' -SplitFiles') }
    if ($controls.cbUalUseV1.IsChecked)      { [void]$sb.Append(' -UseV1') }

    if ($controls.cbUalAuditDataOnly.IsChecked) { [void]$sb.Append(' -AuditDataOnly') }
    $sb.ToString()
}

# Reporting helpers are embedded verbatim in generated collection scripts.
function Protect-MegReportText {
    param([string]$Text)
    if ($Text -match '(?i)(?:\bauthorization\s*[:=]|\bbearer\s+\S|\b(?:access[_ -]?token|refresh[_ -]?token|id[_ -]?token|client[_ -]?secret|client[_ -]?assertion|password|proof)\s*["'']?\s*[:=]|-----BEGIN (?:[A-Z0-9]+ )*PRIVATE KEY-----|eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+)') { return '[REDACTED]' }
    $Text -replace '[\x00-\x1F\x7F\u0085\u2028\u2029]', ' '
}

function Get-MegReportOutput {
    param([string]$Path)
    $count = 0; [long]$bytes = 0; $complete = $true
    try {
        $pending = New-Object 'System.Collections.Generic.Stack[string]'
        $root = Get-Item -LiteralPath $Path -ErrorAction Stop
        if (-not $root.PSIsContainer -or ($root.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Output root is not an ordinary directory.' }
        $pending.Push($root.FullName)
        while ($pending.Count) {
            foreach ($item in @(Get-ChildItem -LiteralPath $pending.Pop() -Force -ErrorAction Stop)) {
                if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { $complete = $false; continue }
                if ($item.PSIsContainer) { $pending.Push($item.FullName) }
                else { $count++; $bytes += $item.Length }
            }
        }
    } catch { $complete = $false }
    [pscustomobject]@{ FileCount = $count; Bytes = $bytes; EnumerationComplete = $complete }
}

function Write-MegCollectionReport {
    param([string]$Path, [object]$Report)
    $json = $Report | ConvertTo-Json -Depth 12 -ErrorAction Stop
    $encoded = [System.Net.WebUtility]::HtmlEncode($json)
    $html = '<!doctype html><html lang="en"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src ''none''; style-src ''unsafe-inline''"><title>M.E.G. Collection Summary</title><style>body{font:16px Segoe UI,Arial,sans-serif;max-width:1000px;margin:40px auto;padding:20px;color:#233044}pre{white-space:pre-wrap;overflow-wrap:anywhere;background:#f1f4f8;padding:20px;border-radius:8px}h1{color:#183653}</style></head><body><h1>M.E.G. Collection Summary</h1><p>Execution observations only. No evidence completeness or integrity certification.</p><pre>' + $encoded + '</pre></body></html>'
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    foreach ($entry in @(@{Name='Collection_Summary.json';Content=$json},@{Name='Collection_Summary.html';Content=$html})) {
        $file = Join-Path $Path $entry.Name
        $stream = [IO.File]::Open($file,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
        try {
            $writer = New-Object System.IO.StreamWriter($stream,$utf8)
            try { $writer.Write($entry.Content); $writer.Flush() } finally { $writer.Dispose() }
        } finally { $stream.Dispose() }
    }
}

function Add-WrappedCmdlet {
    param(
        [System.Text.StringBuilder]$Sb,
        [string]$Label,
        [string]$Line,
        [System.Text.StringBuilder]$PreviewSb
    )
    $labelEsc = Format-MegLiteral $Label
    $requestEsc = Format-MegLiteral (Protect-MegReportText $Line)
    $reportLabel = Format-MegLiteral (Protect-MegReportText $Label)
    [void]$Sb.AppendLine("if (`$null -eq `$script:megCommandResults) { `$script:megCommandResults = @() }")
    [void]$Sb.AppendLine("# MEG-REPORT-COMMAND")
    [void]$Sb.AppendLine("`$megCommandStart = [datetime]::UtcNow")
    [void]$Sb.AppendLine("`$megCommandStatus = 'CompletedWithoutReportedError'")
    [void]$Sb.AppendLine("try {")
    [void]$Sb.AppendLine("    Write-Host ('[RUN] ' + $reportLabel) -ForegroundColor Cyan")
    [void]$Sb.AppendLine("    $Line")
    [void]$Sb.AppendLine("} catch {")
    [void]$Sb.AppendLine("    `$megCommandStatus = 'Failed'")
    [void]$Sb.AppendLine("    `$script:m365Failures += $labelEsc")
    [void]$Sb.AppendLine("    Write-Host ('[ERROR] ' + $reportLabel + ' : command raised an error; raw diagnostic omitted') -ForegroundColor Red")
    [void]$Sb.AppendLine("} finally {")
    [void]$Sb.AppendLine("    `$megCommandEnd = [datetime]::UtcNow")
    [void]$Sb.AppendLine("    `$script:megCommandResults += [pscustomobject]@{ Command = $reportLabel; Requested = $requestEsc; Status = `$megCommandStatus; StartedUtc = `$megCommandStart.ToString('o'); EndedUtc = `$megCommandEnd.ToString('o'); DurationSeconds = [math]::Round((`$megCommandEnd - `$megCommandStart).TotalSeconds,3); Error = if (`$megCommandStatus -eq 'Failed') { 'Command raised an error; raw diagnostic omitted.' } else { `$null } }")
    [void]$Sb.AppendLine("}")
    [void]$Sb.AppendLine("")

    if ($PreviewSb) {
        [void]$PreviewSb.AppendLine($Line)
        [void]$PreviewSb.AppendLine("")
    }
}

function Get-CommandText {
    $appId      = $controls.txtAppId.Text
    $tenantId   = $controls.txtTenantId.Text
    $thumbprint = $controls.txtThumbprint.Text
    $domain     = $controls.txtDomain.Text
    $userId     = $controls.txtGlobalUserId.Text
    $userList   = Split-MultiValue $userId
    $outputRoot = $controls.txtOutputDir.Text

    $errs = @()
    $warns = @()
    if (-not $appId)      { $errs += 'No App ID - pick a tenant first.' }
    if (-not $tenantId)   { $errs += 'No Tenant ID - pick a tenant first.' }
    if (-not $thumbprint) { $errs += 'No certificate thumbprint - pick a tenant first.' }
    if (-not $domain)     { $errs += 'No primary domain - pick a tenant first.' }
    if (-not $outputRoot) { $errs += 'Output directory is required.' }

    $exoSelected   = Get-SelectedCommand -Map $exoCommands
    $graphSelected = Get-SelectedCommand -Map $graphCommands

    $ualRange = $null
    $startDt  = $controls.dpUalStart.SelectedDate
    $endDt    = $controls.dpUalEnd.SelectedDate
    $daysRaw  = if ($controls.txtUalDaysBack.Text) { $controls.txtUalDaysBack.Text.Trim() } else { '' }
    $pullAll  = [bool]$controls.cbUalAll.IsChecked
    $searchId = $controls.txtUalSearchId.Text.Trim()
    $searchName = $controls.txtUalSearchName.Text.Trim()
    $quickUal = [bool]$controls.cbUALTriage.IsChecked
    $graphResume = [bool]$searchId
    $nowUtc = [datetime]::UtcNow

    if ($pullAll) {
        $ualRange = [pscustomobject]@{
            Start  = '(Get-Date).ToUniversalTime().AddDays(-365).ToString("yyyy-MM-ddTHH:mm:ssZ")'
            End    = $null
            Label  = 'PullAll365Days'
            IsExpr = $true
        }
    }
    elseif ($startDt -or $endDt) {
        if (-not $startDt) {
            $errs += 'UAL: Start date required when End date is set.'
        }
        else {
            $effectiveEnd = if ($endDt) { $endDt.Date } else { $nowUtc.Date }
            if ($effectiveEnd -lt $startDt.Date -or $startDt.Date -gt $nowUtc.Date -or $effectiveEnd -gt $nowUtc.Date) {
                $errs += 'UAL: use ordered UTC dates no later than today.'
            }
            else {
                $ualRange = [pscustomobject]@{
                    Start  = Get-MegUalUtcDay -Day $startDt
                    End    = if ($endDt) { Get-MegUalUtcDay -Day $endDt -End -Now $nowUtc } else { $null }
                    Label  = "$($startDt.ToString('yyyyMMdd'))-$(if ($endDt) { $endDt.ToString('yyyyMMdd') } else { 'now' })"
                    IsExpr = $false
                }
            }
        }
    }
    elseif ($daysRaw) {
        $n = 0
        if (-not [int]::TryParse($daysRaw, [ref]$n) -or $n -le 0 -or $n -gt 36500) {
            $errs += "UAL: 'Last N days' must be an integer from 1 to 36500 (got '$daysRaw')."
        }
        else {
            $ualRange = [pscustomobject]@{
                Start  = "(Get-Date).ToUniversalTime().AddDays(-$n).ToString(`"yyyy-MM-ddTHH:mm:ssZ`")"
                End    = $null
                Label  = "Last${n}Days"
                IsExpr = $true
            }
        }
    }

    if ($searchName -and $searchName -notmatch '^[A-Za-z0-9_-]{1,80}
        if (-not $ualRange) { $errs += 'Quick UAL: select a date range or last N days.' }
        if ($controls.txtUalIp.Text.Trim() -or $controls.txtUalService.Text.Trim() -or $controls.txtUalKeyword.Text.Trim() -or $controls.txtUalRecordType.Text.Trim() -or $controls.txtUalObjectId.Text.Trim()) {
            $errs += 'Quick UAL does not support Graph IP, service, keyword, record type or object ID filters. Clear those filters or uncheck Quick UAL.'
        }
        if ($controls.cmbGlobalOutput.SelectedItem.Content -eq 'JSONL') { $errs += 'Quick UAL supports CSV, JSON or SOF-ELK, not JSONL.' }
        try { $quickMax = ConvertTo-MegUalResultLimit $controls.txtQuickUalMaxResults.Text }
        catch { $errs += 'Quick UAL: enter a maximum of 1-5000 results per operation.' }
        $warns += "Quick UAL is limited to $quickMax results per operation; upstream can log errors without throwing. Review logs and use full UAL for exhaustive acquisition."
    }

    if (-not $exoSelected -and -not $graphSelected -and -not $ualRange -and -not $graphResume) {
        $warns += 'No log collections selected.'
    }

    $mailItemIps = Split-MultiValue $controls.txtMailItemsIp.Text
    if ($mailItemIps.Count -gt 1 -and (@('Get-Sessions','Get-MessageIDs') | Where-Object { $exoSelected -contains $_ })) {
        $warns += "Get-Sessions/Get-MessageIDs -IP accepts a single IP only; using the first ($($mailItemIps[0]))."
    }

    $maxEventsRaw = $controls.txtUalMaxEvents.Text.Trim()
    if (($graphResume -or ($ualRange -and -not $quickUal -and $exoSelected -notcontains 'Get-UAL')) -and $controls.cbUalSplitFiles.IsChecked -and $maxEventsRaw) {
        $maxEventsVal = 0
        if (-not [int]::TryParse($maxEventsRaw, [ref]$maxEventsVal) -or $maxEventsVal -le 0) {
            $errs += "UAL: MaxEventsPerFile must be a single positive integer (got '$maxEventsRaw')."
        }
    }

    $numericInputs = @()
    if ($exoSelected -contains 'Get-UAL') {
        if ($controls.txtUalClassicInterval.Text) {
            try { $null = ConvertTo-MegUalInterval $controls.txtUalClassicInterval.Text }
            catch { $errs += 'Classic UAL interval must be decimal minutes between 0.1 and 525600.' }
        }
        if ($controls.txtUalClassicTargetEvents.Text) {
            try { $null = ConvertTo-MegUalResultLimit $controls.txtUalClassicTargetEvents.Text }
            catch { $errs += 'Classic UAL target events must be between 1 and 5000.' }
        }
    }
    if ($graphSelected -contains 'Get-SecurityAlerts') {
        $numericInputs += @{ Label = 'Security alerts DaysBack'; Value = $controls.txtSecAlertDaysBack.Text }
    }
    foreach ($entry in $numericInputs) {
        if ($entry.Value) {
            try { $null = ConvertTo-MegPositiveInteger $entry.Value }
            catch { $errs += "$($entry.Label): enter a positive integer." }
        }
    }

    $controls.txtErrors.Text = ($errs -join [Environment]::NewLine)
    if ($errs.Count -gt 0) {
        $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
        return $null
    }

    $graphSb        = New-Object System.Text.StringBuilder
    $exoSb          = New-Object System.Text.StringBuilder
    $graphPreviewSb = New-Object System.Text.StringBuilder
    $exoPreviewSb   = New-Object System.Text.StringBuilder

    $graphUal = $graphResume -or ($ualRange -and -not $quickUal -and $exoSelected -notcontains 'Get-UAL')
    if ($graphSelected.Count -gt 0 -or $graphUal) {
        $connectLine = "Connect-MgGraph -ClientId $(Format-MegLiteral $appId) -TenantId $(Format-MegLiteral $tenantId) -CertificateThumbprint $(Format-MegLiteral $thumbprint) -NoWelcome"
        [void]$graphSb.AppendLine($connectLine)
        [void]$graphSb.AppendLine('')
        [void]$graphPreviewSb.AppendLine($connectLine)
        [void]$graphPreviewSb.AppendLine('')
        foreach ($cmd in $graphSelected) {
            $skip = Test-CmdletPrerequisite -Cmdlet $cmd
            if ($skip) { $warns += $skip; continue }
            $own = Get-CmdletOwnFlag -Cmdlet $cmd
            $caps = $script:cmdletCapabilities[$cmd]
            if ($script:cmdletUserIdsFormat[$cmd] -eq 'Single' -and $caps -contains 'UserIds' -and $userList.Count -gt 1) {
                # Module only accepts one user for this cmdlet - emit one command per user
                $gNoUser = Get-GlobalFlag -Cmdlet $cmd -SkipCaps 'UserIds'
                foreach ($u in $userList) {
                    Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label "$cmd ($u)" -Line "$cmd -UserIds $(Format-MegLiteral $u)$gNoUser$own"
                }
            }
            else {
                $g = Get-GlobalFlag -Cmdlet $cmd
                Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label $cmd -Line "$cmd$g$own"
            }
        }
        if ($graphUal) {
            $globalFlag = Get-GlobalFlag -Cmdlet 'Get-UALGraph'
            $ualFlags = Get-UalOptionFlag
            $customOpsList = Split-MultiValue $controls.txtUalOperations.Text -CommaOnly
            $opsTail = if ($customOpsList.Count -gt 0) { " -Operations $(Format-PsArray $customOpsList)" } else { '' }
            $label = if ($graphResume) { 'Resume-' + $searchId } else { $ualRange.Label }
            $name = if ($searchName) { $searchName } else { 'SearchName-UAL-' + $label }
            $ualLine = "Get-UALGraph -SearchName $(Format-MegLiteral $name)"
            if ($graphResume) { $ualLine += " -SearchId $(Format-MegLiteral $searchId)" }
            else { $ualLine += Get-MegUalDateTail -Range $ualRange }
            $ualLine += $globalFlag + $ualFlags + $opsTail
            Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label "Get-UALGraph $label" -Line $ualLine
        }
        [void]$graphSb.AppendLine('')
        [void]$graphSb.AppendLine('Disconnect-MgGraph')
        [void]$graphPreviewSb.AppendLine('')
        [void]$graphPreviewSb.AppendLine('Disconnect-MgGraph')
    }

    if ($exoSelected.Count -gt 0 -or ($quickUal -and $ualRange)) {
        $exoConnect = "Connect-ExchangeOnline -CertificateThumbprint $(Format-MegLiteral $thumbprint) -AppId $(Format-MegLiteral $appId) -Organization $(Format-MegLiteral $domain)"
        [void]$exoSb.AppendLine($exoConnect)
        [void]$exoSb.AppendLine('')
        [void]$exoPreviewSb.AppendLine($exoConnect)
        [void]$exoPreviewSb.AppendLine('')
        foreach ($cmd in $exoSelected) {
            $skip = Test-CmdletPrerequisite -Cmdlet $cmd
            if ($skip) { $warns += $skip; continue }
            $own = Get-CmdletOwnFlag -Cmdlet $cmd
            $caps = $script:cmdletCapabilities[$cmd]
            $dateTail = if ($cmd -eq 'Get-UAL') { Get-MegUalDateTail -Range $ualRange }
            elseif ($cmd -eq 'Get-MessageTraceLog' -and $userList.Count -gt 0) {
                ' -StartDate (Get-Date).AddDays(-90) -EndDate (Get-Date)'
            } else { '' }
            if ($script:cmdletUserIdsFormat[$cmd] -eq 'Single' -and $caps -contains 'UserIds' -and $userList.Count -gt 1) {
                # Module only accepts one user for this cmdlet - emit one command per user
                $gNoUser = Get-GlobalFlag -Cmdlet $cmd -SkipCaps 'UserIds'
                foreach ($u in $userList) {
                    Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label "$cmd ($u)" -Line "$cmd -UserIds $(Format-MegLiteral $u)$gNoUser$own$dateTail"
                }
            }
            else {
                $g = Get-GlobalFlag -Cmdlet $cmd
                Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label $cmd -Line "$cmd$g$own$dateTail"
            }
        }
        [void]$exoSb.AppendLine('')
        if ($quickUal -and $ualRange) {
            $quickOps = Split-MultiValue $controls.txtUalOperations.Text -CommaOnly
            if ($quickOps.Count -eq 0) { $quickOps = Split-MultiValue $ualOperationsListText -CommaOnly }
            $quickLine = "Get-QuickUALOperations -Operations $(Format-PsArray $quickOps) -MaxResults $quickMax"
            $quickLine += Get-MegUalDateTail -Range $ualRange
            $quickLine += Get-GlobalFlag -Cmdlet 'Get-QuickUALOperations'
            Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label 'Quick UAL (limited triage; completeness unverified)' -Line $quickLine
        }
        [void]$exoSb.AppendLine('Disconnect-ExchangeOnline -Confirm:$false')
        [void]$exoPreviewSb.AppendLine('')
        [void]$exoPreviewSb.AppendLine('Disconnect-ExchangeOnline -Confirm:$false')
    }

    $previewSb = New-Object System.Text.StringBuilder
    if ($graphPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('# --- Graph window ---')
        [void]$previewSb.Append($graphPreviewSb.ToString())
    }
    if ($graphPreviewSb.Length -gt 0 -and $exoPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('')
    }
    if ($exoPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('# --- EXO window ---')
        [void]$previewSb.Append($exoPreviewSb.ToString())
    }

    $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
    [pscustomobject]@{
        Preview = $previewSb.ToString()
        TenantId = $tenantId
        AppId = $appId
        OutputRoot = $outputRoot
        CertificateThumbprint = $thumbprint
        PrimaryDomain = $domain
        Graph   = $graphSb.ToString()
        Exo     = $exoSb.ToString()
    }
}

function Format-StagedCommand {
    param(
        [string]$Body,
        [ValidateSet('Graph','Exo')][string]$Phase = 'Graph',
        [string]$RunStamp,
        [string]$CaseReference = '',
        [string]$Examiner = ''
    )

    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0) { return $Body }
    $tenantDir     = Join-Path $ConfigRoot $script:tenantConfigs[$idx].FolderName
    $tenantDirLit  = Format-MegLiteral $tenantDir
    $outputRootLit = Format-MegLiteral $controls.txtOutputDir.Text
    if (-not $RunStamp) { $RunStamp = Get-Date -Format 'yyyyMMdd_HHmmss' }

    $modules = if ($Phase -eq 'Graph') {
        @('Microsoft.Graph.Authentication','Microsoft-Extractor-Suite')
    } else {
        @('ExchangeOnlineManagement','Microsoft-Extractor-Suite')
    }
    $moduleList = ($modules | ForEach-Object { "'$_'" }) -join ','

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("`$Host.UI.RawUI.WindowTitle = 'M365 GUI - $Phase'")
    [void]$sb.AppendLine("`$ErrorActionPreference = 'Stop'")
    foreach ($helper in 'Get-MegReportOutput','Write-MegCollectionReport','Protect-MegReportText') {
        [void]$sb.AppendLine("function $helper {")
        [void]$sb.AppendLine((Get-Command $helper -CommandType Function).Definition)
        [void]$sb.AppendLine('}')
    }
    [void]$sb.AppendLine("`$megPhaseStart = [datetime]::UtcNow")
    [void]$sb.AppendLine("`$script:megCommandResults = @()")
    $plannedCount = [regex]::Matches($Body, '(?m)^# MEG-REPORT-COMMAND\r?$').Count
    [void]$sb.AppendLine("try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { Write-Warning `"Execution policy change failed: `$(`$_.Exception.Message)`" }")
    [void]$sb.AppendLine("if (`$PSVersionTable.PSEdition -eq 'Core') {")
    [void]$sb.AppendLine("    # Make Windows PowerShell CurrentUser modules visible when running under pwsh")
    [void]$sb.AppendLine("    `$winPsUserModules = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WindowsPowerShell\Modules'")
    [void]$sb.AppendLine("    if ((Test-Path `$winPsUserModules) -and `$env:PSModulePath -notlike `"*`$winPsUserModules*`") { `$env:PSModulePath += ';' + `$winPsUserModules }")
    [void]$sb.AppendLine("}")
    [void]$sb.AppendLine("`$runStamp   = $(Format-MegLiteral $RunStamp)")
    [void]$sb.AppendLine("`$tenantDir  = $tenantDirLit")
    [void]$sb.AppendLine("`$outputRoot = $outputRootLit")
    [void]$sb.AppendLine("`$stagingDir = Join-Path `$tenantDir ('_staging\' + `$runStamp + '_$Phase')")
    [void]$sb.AppendLine("`$finalDir   = Join-Path `$outputRoot (`$runStamp + '\$Phase')")
    [void]$sb.AppendLine("if (Test-Path -LiteralPath `$stagingDir -ErrorAction Stop) { throw `"Staging directory already exists: `$stagingDir`" }")
    [void]$sb.AppendLine("New-Item -ItemType Directory -Path `$stagingDir -ErrorAction Stop | Out-Null")
    [void]$sb.AppendLine("New-Item -ItemType Directory -Path `$finalDir   -Force | Out-Null")
    [void]$sb.AppendLine("`$script:m365Failures = @()")
    [void]$sb.AppendLine("try {")
    [void]$sb.AppendLine("foreach (`$m in $moduleList) {")
    [void]$sb.AppendLine("    try { Import-Module `$m -ErrorAction Stop } catch { Write-Host `"[ERROR] Could not import `$m; raw diagnostic omitted.`" -ForegroundColor Red; throw }")
    [void]$sb.AppendLine("}")
    [void]$sb.AppendLine("Set-Location -LiteralPath `$stagingDir -ErrorAction Stop")
    [void]$sb.Append($Body)
    [void]$sb.AppendLine("} catch {")
    [void]$sb.AppendLine("    `$script:m365Failures += 'Phase initialization or cleanup'")
    [void]$sb.AppendLine("    Write-Host '[ERROR] Phase failed; raw diagnostic omitted.' -ForegroundColor Red")
    [void]$sb.AppendLine("} finally {")
    [void]$sb.AppendLine("    try {")
    [void]$sb.AppendLine("    Set-Location -LiteralPath `$tenantDir -ErrorAction Stop")
    [void]$sb.AppendLine("    foreach (`$item in @(Get-ChildItem -LiteralPath `$stagingDir -Force -ErrorAction Stop)) {")
    [void]$sb.AppendLine("        `$destination = Join-Path `$finalDir `$item.Name")
    [void]$sb.AppendLine("        if (Test-Path -LiteralPath `$destination -ErrorAction Stop) { throw `"Evidence destination already exists: `$destination`" }")
    [void]$sb.AppendLine("        Move-Item -LiteralPath `$item.FullName -Destination `$destination -ErrorAction Stop")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    if (Get-ChildItem -LiteralPath `$stagingDir -Force -ErrorAction Stop) {")
    [void]$sb.AppendLine("        Write-Host `"[WARN] Some files could not be moved and remain in: `$stagingDir`" -ForegroundColor Yellow")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Evidence transfer incomplete'")
    [void]$sb.AppendLine("    } else {")
    [void]$sb.AppendLine("        [System.IO.Directory]::Delete(`$stagingDir, `$false)")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    } catch {")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Evidence transfer failed'")
    [void]$sb.AppendLine("        Write-Host `"[ERROR] Evidence transfer failed; inspect staging directory `$stagingDir. Raw diagnostic omitted.`" -ForegroundColor Red")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    try {")
    [void]$sb.AppendLine("        `$megOutput = Get-MegReportOutput -Path `$finalDir")
    [void]$sb.AppendLine("        if (-not `$megOutput.EnumerationComplete) { `$script:m365Failures += 'Output enumeration incomplete' }")
    [void]$sb.AppendLine("        if (`$script:megCommandResults.Count -lt $plannedCount) { `$script:m365Failures += 'Not all planned commands attempted' }")
    [void]$sb.AppendLine("        `$megEnd = [datetime]::UtcNow")
    [void]$sb.AppendLine("        `$megReport = [ordered]@{ SchemaVersion = 1; ToolVersion = '$script:MegVersion'; CollectionId = `$runStamp; Phase = '$Phase'; CaseReference = $(Format-MegLiteral (Protect-MegReportText $CaseReference)); Examiner = $(Format-MegLiteral (Protect-MegReportText $Examiner)); ConfiguredTenantId = $(Format-MegLiteral ([string]$controls.txtTenantId.Text)); ConfiguredAppId = $(Format-MegLiteral ([string]$controls.txtAppId.Text)); StartedUtc = `$megPhaseStart.ToString('o'); EndedUtc = `$megEnd.ToString('o'); DurationSeconds = [math]::Round((`$megEnd - `$megPhaseStart).TotalSeconds,3); Runtime = `$PSVersionTable.PSVersion.ToString(); Modules = @(Get-Module | ForEach-Object { [pscustomobject]@{ Name = `$_.Name; Version = `$_.Version.ToString() } }); PlannedCommandCount = $plannedCount; NotAttemptedCount = [math]::Max(0, $plannedCount - `$script:megCommandResults.Count); Commands = @(`$script:megCommandResults); Failures = @(`$script:m365Failures | ForEach-Object { Protect-MegReportText `$_ }); Output = `$megOutput; StagingRemains = (Test-Path -LiteralPath `$stagingDir); Status = if (`$script:m365Failures.Count -or -not `$megOutput.EnumerationComplete -or `$script:megCommandResults.Count -lt $plannedCount) { 'IncompleteOrErrors' } else { 'NoReportedErrors' }; Completeness = 'Not independently verified'; Integrity = 'Not assessed' }")
    [void]$sb.AppendLine("        Write-MegCollectionReport -Path `$finalDir -Report `$megReport")
    [void]$sb.AppendLine("    } catch {")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Collection report generation failed'")
    [void]$sb.AppendLine("        Write-Warning 'Collection report could not be fully written; existing files were not overwritten.'")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    Write-Host `"$Phase output destination: `$finalDir`"")
    [void]$sb.AppendLine("    if (`$script:m365Failures.Count -gt 0) {")
    [void]$sb.AppendLine("        Write-Host ''")
    [void]$sb.AppendLine("        Write-Host `"[SUMMARY] `$(`$script:m365Failures.Count) failure(s) recorded in $Phase phase:`" -ForegroundColor Yellow")
    [void]$sb.AppendLine("        `$script:m365Failures | ForEach-Object { Write-Host ('  - ' + (Protect-MegReportText `$_)) -ForegroundColor Yellow }")
    [void]$sb.AppendLine("        throw 'Collection phase incomplete; review errors and retained staging files.'")
    [void]$sb.AppendLine("    } else {")
    [void]$sb.AppendLine("        Write-Host `"[SUMMARY] All $Phase cmdlets completed without reported errors; validate collection completeness separately.`" -ForegroundColor Green")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("}")
    $sb.ToString()
}

# ----------------------------------------
# Module management helpers (M.E.G Setup tab)
# Pure PowerShellGet logic - no $controls/WPF. Injected into the setup worker
# runspace by name; keep param() inside the body (rehydration/tests rely on it).
# ----------------------------------------
function Get-GraphSubmoduleName {
    param([Parameter(Mandatory)][ValidateSet('Graph','Beta')][string]$Family)

    $all = @(Get-InstalledModule -Name 'Microsoft.Graph.*' -ErrorAction SilentlyContinue)
    $names = switch ($Family) {
        'Graph' { $all | Where-Object { $_.Name -notlike 'Microsoft.Graph.Beta*' } }
        'Beta'  { $all | Where-Object { $_.Name -like 'Microsoft.Graph.Beta.*' } }
    }
    # Authentication last: every other submodule depends on it, so it must be
    # uninstalled after them
    ,@($names | Select-Object -ExpandProperty Name -Unique | Sort-Object |
        Sort-Object { if ($_ -eq 'Microsoft.Graph.Authentication') { 1 } else { 0 } })
}

function Get-ModuleUpdateStatus {
    param([Parameter(Mandatory)][string]$Name)

    # PowerShellGet Version values can be strings with prerelease suffixes;
    # strip the suffix and cast defensively
    $toVersion = {
        param($v)
        $base = ("$v" -split '-')[0]
        $out = $null
        if ([version]::TryParse($base, [ref]$out)) { $out } else { $null }
    }

    $installed = @(Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue |
        Sort-Object { & $toVersion $_.Version } -Descending)
    $highest = if ($installed.Count -gt 0) { $installed[0] } else { $null }

    $scope = $null
    if ($installed.Count -gt 0) {
        $scopes = @($installed | ForEach-Object {
            if ("$($_.InstalledLocation)" -like "$env:ProgramFiles*") { 'AllUsers' } else { 'CurrentUser' }
        } | Select-Object -Unique)
        if ($scopes.Count -gt 1) { $scope = 'Mixed' } else { $scope = $scopes[0] }
    }

    $found = $null
    try { $found = Find-Module -Name $Name -Repository PSGallery -ErrorAction Stop }
    catch { $found = $null }

    $latestV  = if ($found)   { & $toVersion $found.Version }   else { $null }
    $highestV = if ($highest) { & $toVersion $highest.Version } else { $null }

    $status =
        if ($installed.Count -eq 0) { 'NotInstalled' }
        elseif (-not $found)        { 'GalleryUnreachable' }
        elseif ($latestV -and $highestV) {
            if ($latestV -gt $highestV) { 'UpdateAvailable' } else { 'Current' }
        }
        else {
            # Unparseable version on either side: fall back to string equality
            if ("$($found.Version)" -eq "$($highest.Version)") { 'Current' } else { 'UpdateAvailable' }
        }

    @{
        Name              = $Name
        InstalledVersions = @($installed | ForEach-Object { "$($_.Version)" })
        HighestInstalled  = if ($highest) { "$($highest.Version)" } else { $null }
        Scope             = $scope
        Latest            = if ($found) { "$($found.Version)" } else { $null }
        Status            = $status
        StaleCount        = [Math]::Max(0, $installed.Count - 1)
    }
}

function Remove-OldModuleVersion {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$KeepVersion,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $removed = 0
    $warned  = 0
    $all = @()
    try { $all = @(Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue) }
    catch {
        [void]$Log.AppendLine("[WARN] $Name : could not enumerate installed versions - $($_.Exception.Message)")
        $warned++
    }
    foreach ($m in $all) {
        if ("$($m.Version)" -eq $KeepVersion) { continue }
        if (-not $PSCmdlet.ShouldProcess("$Name $($m.Version)", "Remove superseded module version")) { continue }
        try {
            Uninstall-Module -Name $Name -RequiredVersion "$($m.Version)" -Force -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $Name $($m.Version) removed (superseded by $KeepVersion).")
            $removed++
        }
        catch {
            [void]$Log.AppendLine("[WARN] $Name $($m.Version) could not be removed - $($_.Exception.Message) If this is the Program Files copy, remove it from an elevated session.")
            $warned++
        }
    }
    @{ Removed = $removed; Warned = $warned }
}

function Invoke-ModuleUpdate {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $status = Get-ModuleUpdateStatus -Name $Name

    switch ($status.Status) {
        'NotInstalled' {
            [void]$Log.AppendLine("[SKIP] $Name not installed - use Install Selected first.")
            return
        }
        'GalleryUnreachable' {
            [void]$Log.AppendLine("[WARN] $Name : could not query PSGallery for the latest version.")
            return
        }
        'UpdateAvailable' {
            [void]$Log.AppendLine("[RUN]  Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber  ($($status.HighestInstalled) -> $($status.Latest))")
            Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $Name updated $($status.HighestInstalled) -> $($status.Latest).")
            if ($status.Scope -in @('AllUsers','Mixed')) {
                [void]$Log.AppendLine("[WARN] $Name $($status.HighestInstalled) also exists in Program Files (AllUsers); the new CurrentUser $($status.Latest) takes precedence. Remove the old copy from an elevated session.")
            }
            [void](Remove-OldModuleVersion -Name $Name -KeepVersion $status.Latest -Log $Log)
        }
        'Current' {
            [void]$Log.AppendLine("[SKIP] $Name already current at $($status.HighestInstalled).")
            if ($status.StaleCount -gt 0) {
                [void]$Log.AppendLine("[RUN]  Removing $($status.StaleCount) stale version(s) of $Name.")
                [void](Remove-OldModuleVersion -Name $Name -KeepVersion $status.HighestInstalled -Log $Log)
            }
        }
    }

    # Graph meta-modules: also sweep stale versions of every installed submodule
    $family = $null
    if ($Name -eq 'Microsoft.Graph') { $family = 'Graph' }
    elseif ($Name -eq 'Microsoft.Graph.Beta') { $family = 'Beta' }
    if ($family) {
        foreach ($sub in (Get-GraphSubmoduleName -Family $family)) {
            $subAll = @(Get-InstalledModule -Name $sub -AllVersions -ErrorAction SilentlyContinue |
                Sort-Object { [version](("$($_.Version)" -split '-')[0]) } -Descending)
            if ($subAll.Count -gt 1) {
                [void](Remove-OldModuleVersion -Name $sub -KeepVersion "$($subAll[0].Version)" -Log $Log)
            }
        }
    }
}

function Invoke-ModuleUninstall {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $family = $null
    if ($Name -eq 'Microsoft.Graph') { $family = 'Graph' }
    elseif ($Name -eq 'Microsoft.Graph.Beta') { $family = 'Beta' }

    # Meta-modules first (submodules are their dependencies), Authentication
    # last (everything depends on it) - Get-GraphSubmoduleName orders it last
    $targets = @($Name)
    if ($family) {
        $subs = Get-GraphSubmoduleName -Family $family
        if ($family -eq 'Graph') {
            $betaRemains = @(Get-InstalledModule -Name 'Microsoft.Graph.Beta*' -ErrorAction SilentlyContinue).Count -gt 0
            if ($betaRemains -and ($subs -contains 'Microsoft.Graph.Authentication')) {
                $subs = @($subs | Where-Object { $_ -ne 'Microsoft.Graph.Authentication' })
                [void]$Log.AppendLine("[INFO] Keeping Microsoft.Graph.Authentication - installed Microsoft.Graph.Beta modules depend on it.")
            }
        }
        elseif ($family -eq 'Beta') {
            # If no non-Beta Graph module remains, Authentication would be orphaned
            $graphRemains = @(Get-InstalledModule -Name 'Microsoft.Graph' -ErrorAction SilentlyContinue).Count -gt 0 -or
                            @(Get-GraphSubmoduleName -Family 'Graph' | Where-Object { $_ -ne 'Microsoft.Graph.Authentication' }).Count -gt 0
            if (-not $graphRemains -and @(Get-InstalledModule -Name 'Microsoft.Graph.Authentication' -ErrorAction SilentlyContinue).Count -gt 0) {
                $subs = @($subs) + @('Microsoft.Graph.Authentication')
            }
        }
        [void]$Log.AppendLine("[INFO] $Name is a meta-module - also removing $(@($subs).Count) submodule(s).")
        $targets = @($targets) + @($subs)
    }

    foreach ($t in $targets) {
        if (-not (Get-InstalledModule -Name $t -ErrorAction SilentlyContinue)) {
            [void]$Log.AppendLine("[SKIP] $t not installed.")
            continue
        }
        if (-not $PSCmdlet.ShouldProcess($t, "Uninstall all module versions")) { continue }
        try {
            Uninstall-Module -Name $t -AllVersions -Force -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $t uninstalled.")
        }
        catch {
            # One stuck version must not keep the rest installed - retry per version
            $failedCount = 0
            foreach ($v in @(Get-InstalledModule -Name $t -AllVersions -ErrorAction SilentlyContinue)) {
                try { Uninstall-Module -Name $t -RequiredVersion "$($v.Version)" -Force -ErrorAction Stop }
                catch {
                    $failedCount++
                    [void]$Log.AppendLine("[WARN] $t $($v.Version) could not be removed - $($_.Exception.Message) If this is the Program Files copy, remove it from an elevated session.")
                }
            }
            if ($failedCount -eq 0) { [void]$Log.AppendLine("[OK]   $t uninstalled (per-version).") }
        }
    }
}

function ConvertTo-MegModuleStatusRow {
    param([hashtable]$Status)
    [pscustomobject]@{
        Name = [string]$Status.Name
        Installed = if ($Status.HighestInstalled) { [string]$Status.HighestInstalled } else { 'Not detected' }
        Scope = if ($Status.Scope) { [string]$Status.Scope } else { '-' }
        Latest = if ($Status.Latest) { [string]$Status.Latest } else { 'Unknown' }
        Status = switch ($Status.Status) {
            'Current' { 'Current' }
            'UpdateAvailable' { 'Update available' }
            'NotInstalled' { 'Not detected' }
            'GalleryUnreachable' { 'Gallery unreachable' }
            default { 'Unverified' }
        }
    }
}

function Invoke-SetupAction {
    param([ValidateSet('Install','Update','Uninstall','Check')][string]$Action)

    $selected = @()
    if ($Action -eq 'Check') {
        # Check is read-only and surveys everything, regardless of checkboxes
        foreach ($v in $setupItems.Values) { $selected += $v }
    }
    else {
        foreach ($key in $setupItems.Keys) {
            if ($controls[$key] -and $controls[$key].IsChecked) {
                $selected += $setupItems[$key]
            }
        }
        if ($selected.Count -eq 0) {
            $controls.txtErrors.Text = 'Nothing selected — tick one or more items in the M.E.G Setup tab.'
            return
        }
    }
    $controls.txtErrors.Text = ''

    if ($Action -ne 'Check') {
        $confirmText = "Run $Action for $($selected.Count) item(s) in this session (CurrentUser scope)?"
        if ($Action -eq 'Update') {
            $confirmText += " Older side-by-side versions are removed after a successful update."
        }
        if ($Action -eq 'Uninstall' -and @($selected | Where-Object { $_.Name -in 'Microsoft.Graph','Microsoft.Graph.Beta' }).Count -gt 0) {
            $confirmText += " Graph meta-modules are removed together with their Microsoft.Graph.* submodules."
        }
        $confirm = [System.Windows.MessageBox]::Show(
            $confirmText,
            "M.E.G Setup - $Action",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Question)
        if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }
    }

    # Flatten selection to plain data for the worker runspace
    $items = @(foreach ($i in $selected) { @{ Name = [string]$i.Name; Type = [string]$i.Type } })

    # The worker runspace does not inherit script functions - ship definitions
    $helpers = @{}
    foreach ($h in @('Get-GraphSubmoduleName','Get-ModuleUpdateStatus','Remove-OldModuleVersion','Invoke-ModuleUpdate','Invoke-ModuleUninstall','ConvertTo-MegModuleStatusRow')) {
        $helpers[$h] = (Get-Command $h -CommandType Function).Definition
    }

    $controls.gridSetupStatus.ItemsSource = $null
    $controls.txtSetupCommands.Text = "# M.E.G Setup - $Action starting..."
    Set-Status "M.E.G Setup: $Action running..."

    Start-AsyncTask `
        -TaskArgs @{ Action = $Action; Items = $items; Helpers = $helpers } `
        -DisableButtons @('btnSetupCheck','btnSetupInstall','btnSetupUpdate','btnSetupUninstall') `
        -Work {
            param($Sync, $TaskArgs)

            $Action = $TaskArgs.Action
            foreach ($kv in $TaskArgs.Helpers.GetEnumerator()) {
                Set-Item -Path "function:$($kv.Key)" -Value ([scriptblock]::Create($kv.Value))
            }
            $log = New-Object System.Text.StringBuilder
            [void]$log.AppendLine("# M.E.G Setup - $Action (CurrentUser scope)")
            [void]$log.AppendLine('')
            if ($Action -eq 'Check') {
                [void]$log.AppendLine("[INFO] GUI PowerShell: $($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)")
                $userModDir = if ($PSVersionTable.PSEdition -eq 'Core') { 'PowerShell\Modules' } else { 'WindowsPowerShell\Modules' }
                [void]$log.AppendLine("[INFO] CurrentUser installs target: $(Join-Path ([Environment]::GetFolderPath('MyDocuments')) $userModDir)")
                if ($PSVersionTable.PSEdition -eq 'Core') {
                    [void]$log.AppendLine("[WARN] M.E.G is running under PowerShell 7 - Setup installs land in Documents\PowerShell\Modules, which the Windows PowerShell 5.1 EXO window cannot see.")
                }
                [void]$log.AppendLine('')
            }
            $Sync.Log = $log.ToString()

            $hasPsItem = $TaskArgs.Items | Where-Object { $_.Type -eq 'Module' -or $_.Type -eq 'Script' }
            if ($hasPsItem -and $Action -ne 'Check') {
                try {
                    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop
                    [void]$log.AppendLine('[INFO] Process execution policy set to Bypass.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] Could not set execution policy: $($_.Exception.Message)")
                }
            }
            if ($hasPsItem) {
                try {
                    Import-Module PackageManagement -ErrorAction Stop
                    Import-Module PowerShellGet     -ErrorAction Stop
                    [void]$log.AppendLine('[INFO] PackageManagement and PowerShellGet imported.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] Could not import PowerShellGet: $($_.Exception.Message)")
                }
            }
            if ($Action -eq 'Install' -and $hasPsItem) {
                try {
                    if (-not (Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue)) {
                        Register-PSRepository -Default
                    }
                    Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction SilentlyContinue
                    [void]$log.AppendLine('[INFO] PSGallery registered and trusted.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] PSGallery setup: $($_.Exception.Message)")
                }
            }
            $Sync.Log = $log.ToString()

            $statusRows = @()
            foreach ($item in $TaskArgs.Items) {
                $name = $item.Name
                $Sync.Status = "M.E.G Setup: $Action $name..."
                try {
                    switch ($item.Type) {
                        'Module' {
                            switch ($Action) {
                                'Install' {
                                    [void]$log.AppendLine("[RUN]  Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber")
                                    $Sync.Log = $log.ToString()
                                    Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name installed.")
                                    # Repeated installs must not accumulate versions
                                    $postStatus = Get-ModuleUpdateStatus -Name $name
                                    if ($postStatus.HighestInstalled) {
                                        [void](Remove-OldModuleVersion -Name $name -KeepVersion $postStatus.HighestInstalled -Log $log)
                                    }
                                }
                                'Update'    { Invoke-ModuleUpdate -Name $name -Log $log }
                                'Uninstall' { Invoke-ModuleUninstall -Name $name -Log $log }
                                'Check' {
                                    $s = Get-ModuleUpdateStatus -Name $name
                                    $statusRows += ConvertTo-MegModuleStatusRow -Status $s
                                    $installedDesc = 'not installed'
                                    if ($s.Status -ne 'NotInstalled') {
                                        $installedDesc = "installed $($s.HighestInstalled) ($($s.Scope))"
                                        if ($s.StaleCount -gt 0) { $installedDesc += " +$($s.StaleCount) stale" }
                                    }
                                    $latestDesc = 'latest ?'
                                    if ($s.Latest) { $latestDesc = "latest $($s.Latest)" }
                                    $verdict = switch ($s.Status) {
                                        'Current'            { 'current' }
                                        'UpdateAvailable'    { "UPDATE AVAILABLE $($s.HighestInstalled) -> $($s.Latest)" }
                                        'NotInstalled'       { '-' }
                                        'GalleryUnreachable' { 'gallery unreachable' }
                                    }
                                    [void]$log.AppendLine(("{0,-28} {1,-38} {2,-16} {3}" -f $name, $installedDesc, $latestDesc, $verdict))
                                    if ($name -in 'Microsoft.Graph','Microsoft.Graph.Beta') {
                                        $fam = 'Graph'
                                        if ($name -eq 'Microsoft.Graph.Beta') { $fam = 'Beta' }
                                        $subs = Get-GraphSubmoduleName -Family $fam
                                        if ($subs.Count -gt 0) {
                                            $staleSubs = 0
                                            foreach ($sub in $subs) {
                                                $staleSubs += [Math]::Max(0, @(Get-InstalledModule -Name $sub -AllVersions -ErrorAction SilentlyContinue).Count - 1)
                                            }
                                            [void]$log.AppendLine(("{0,-28} {1} submodule(s) installed, {2} stale submodule version(s)" -f '', $subs.Count, $staleSubs))
                                        }
                                    }
                                }
                            }
                        }
                        'Script' {
                            switch ($Action) {
                                'Install' {
                                    [void]$log.AppendLine("[RUN]  Install-Script -Name $name -Scope CurrentUser -Force")
                                    $Sync.Log = $log.ToString()
                                    Install-Script -Name $name -Scope CurrentUser -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script installed.")
                                }
                                'Update' {
                                    [void]$log.AppendLine("[RUN]  Install-Script -Name $name -Scope CurrentUser -Force")
                                    $Sync.Log = $log.ToString()
                                    Install-Script -Name $name -Scope CurrentUser -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script updated.")
                                }
                                'Uninstall' {
                                    [void]$log.AppendLine("[RUN]  Uninstall-Script -Name $name -Force")
                                    $Sync.Log = $log.ToString()
                                    Uninstall-Script -Name $name -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script uninstalled.")
                                }
                            }
                        }
                        'Git' {
                            $wingetArgs = switch ($Action) {
                                'Install'   { @('install', $name, '--silent', '--accept-package-agreements', '--accept-source-agreements') }
                                'Update'    { @('upgrade', $name, '--silent', '--accept-package-agreements', '--accept-source-agreements') }
                                'Uninstall' { @('uninstall', $name, '--silent') }
                            }
                            [void]$log.AppendLine("[RUN]  winget $($wingetArgs -join ' ')")
                            $Sync.Log = $log.ToString()
                            $wingetOut = & winget @wingetArgs 2>&1 | Out-String
                            if ($wingetOut.Trim()) { [void]$log.AppendLine($wingetOut.TrimEnd()) }
                            if ($LASTEXITCODE -ne 0) { throw "winget exited with code $LASTEXITCODE" }
                            [void]$log.AppendLine("[OK]   $name ($Action via winget) complete.")
                        }
                    }
                }
                catch {
                    [void]$log.AppendLine("[FAIL] $name : $($_.Exception.Message)")
                    if ($Action -eq 'Check' -and -not @($statusRows | Where-Object { $_.Name -eq $name }).Count) {
                        $statusRows += [pscustomobject]@{ Name = $name; Installed = 'Unknown'; Scope = 'Unknown'; Latest = 'Unknown'; Status = 'Check failed' }
                    }
                }
                $Sync.Log = $log.ToString()
            }

            [void]$log.AppendLine('')
            [void]$log.AppendLine('# Done.')
            $Sync.Log = $log.ToString()
            $Sync.Result = @{ Action = $Action; Rows = @($statusRows) }
            $Sync.Done = $true
        } `
        -OnProgress {
            param($Sync)
            if ($Sync.Status) { Set-Status $Sync.Status }
            if ($Sync.Log -and $controls.txtSetupCommands.Text -ne $Sync.Log) {
                $controls.txtSetupCommands.Text = $Sync.Log
                $controls.txtSetupCommands.ScrollToEnd()
            }
        } `
        -OnComplete {
            param($Sync)
            if ($Sync.Log) {
                $controls.txtSetupCommands.Text = $Sync.Log
                $controls.txtSetupCommands.ScrollToEnd()
            }
            if ($Sync.Error) {
                $controls.txtErrors.Text = "Setup task error: $($Sync.Error)"
                Set-Status ''
            }
            else {
                if ($Sync.Result -and $Sync.Result.Action -eq 'Check') { $controls.gridSetupStatus.ItemsSource = @($Sync.Result.Rows) }
                $actionLabel = if ($Sync.Result -and $Sync.Result.Action) { $Sync.Result.Action } else { 'action' }
                Set-Status "M.E.G Setup: $actionLabel complete."
            }
        }
}

# ----------------------------------------
# Background task plumbing (one task at a time)
# ----------------------------------------
# Pattern: the worker runspace writes plain values (strings/bools/hashtables of
# strings) into a synchronized hashtable; a DispatcherTimer on the UI thread
# polls it. Worker scriptblocks must only reference $Sync and $TaskArgs -
# $controls/$window/$script: variables do not exist in the worker runspace.
$script:AsyncJob   = $null
$script:AsyncTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:AsyncTimer.Interval = [TimeSpan]::FromMilliseconds(250)

function Start-AsyncTask {
    param(
        [Parameter(Mandatory)][scriptblock]$Work,   # param($Sync,$TaskArgs) - runs in background runspace
        [hashtable]$TaskArgs = @{},                 # plain data only
        [string[]]$DisableButtons = @(),
        [scriptblock]$OnProgress = $null,           # param($Sync) - UI thread, every tick
        [scriptblock]$OnComplete = $null            # param($Sync) - UI thread, once
    )

    if ($script:AsyncJob) {
        $controls.txtErrors.Text = 'Another background task is still running.'
        return
    }

    $sync = [hashtable]::Synchronized(@{
        Status = ''      # short transient text for the status bar
        Log    = ''      # full log text (setup actions)
        Done   = $false
        Result = $null   # plain hashtable describing the outcome
        Error  = $null   # terminal error message string
    })

    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.ThreadOptions  = 'ReuseThread'
    $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($Work).AddArgument($sync).AddArgument($TaskArgs)

    foreach ($name in $DisableButtons) {
        if ($controls[$name]) { $controls[$name].IsEnabled = $false }
    }

    $script:AsyncJob = @{
        PowerShell = $ps
        Runspace   = $rs
        Handle     = $ps.BeginInvoke()
        Sync       = $sync
        OnProgress = $OnProgress
        OnComplete = $OnComplete
        Buttons    = $DisableButtons
    }
    $script:AsyncTimer.Start()
}

$script:AsyncTimer.Add_Tick({
    $job = $script:AsyncJob
    if (-not $job) { $script:AsyncTimer.Stop(); return }
    $sync = $job.Sync

    if ($job.OnProgress) { & $job.OnProgress $sync }

    if ($sync.Done -or $job.Handle.IsCompleted) {
        $script:AsyncTimer.Stop()
        $script:AsyncJob = $null
        try { [void]$job.PowerShell.EndInvoke($job.Handle) }
        catch { if (-not $sync.Error) { $sync.Error = $_.Exception.Message } }
        $job.PowerShell.Dispose()
        $job.Runspace.Close()
        $job.Runspace.Dispose()

        foreach ($name in $job.Buttons) {
            if ($controls[$name]) { $controls[$name].IsEnabled = $true }
        }
        Update-TenantButtonState
        if ($job.OnComplete) { & $job.OnComplete $sync }
    }
})

# ----------------------------------------
# Event wiring
# ----------------------------------------
$controls.btnHealthCheck.Add_Click({
    if ($script:AsyncJob) { return }
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) { return }
    $config = $script:tenantConfigs[$idx]
    $output = [string]$controls.txtOutputDir.Text
    $cloud = [bool]$controls.cbHealthCloud.IsChecked
    $healthDefs = @{}
    foreach ($name in 'ConvertTo-MegHealthRow','Get-MegHealthSummary','Test-MegHealthIdentity','Get-MegCertificateHealth','Get-MegOutputHealth','Get-MegPermissionHealth') {
        $healthDefs[$name] = (Get-Command $name -CommandType Function).Definition
    }
    $permissionData = $null
    try { $permissionData = Get-MegHealthReadbackDefinition -InstallerText $installerScriptText }
    catch { Write-Verbose 'Permission read-back definitions unavailable.' }
    $controls.gridHealthResults.ItemsSource = $null
    $controls.txtHealthSummary.Text = 'Checking selected tenant...'
    $argsHealth = @{
        Config = $config; Output = $output; Cloud = $cloud; Definitions = $healthDefs; PermissionData = $permissionData
        GraphSelected = [bool](@(Get-SelectedCommand -Map $graphCommands).Count)
        ExoSelected = [bool](@(Get-SelectedCommand -Map $exoCommands).Count -or $controls.cbUALTriage.IsChecked)
        UalGraph = [bool]($controls.txtUalSearchId.Text.Trim() -or (-not $controls.cbUALTriage.IsChecked -and -not $controls.cbUALClassic.IsChecked -and ($controls.cbUalAll.IsChecked -or $controls.dpUalStart.SelectedDate -or $controls.dpUalEnd.SelectedDate -or $controls.txtUalDaysBack.Text.Trim())))
    }
    # Prevent tenant selection and competing authentication/setup while the worker is active.
    Start-AsyncTask -TaskArgs $argsHealth -DisableButtons @('btnHealthCheck','cmbTenant','btnRefresh','btnTestUal','btnUninstall','btnInstall','btnBuild','btnExecute','btnSetupCheck','btnSetupInstall','btnSetupUpdate','btnSetupUninstall','txtOutputDir','cbHealthCloud') -Work {
        param($Sync,$TaskArgs)
        $ProgressPreference = 'SilentlyContinue'
        try {
            foreach ($entry in $TaskArgs.Definitions.GetEnumerator()) { Set-Item -LiteralPath ("Function:\" + $entry.Key) -Value ([scriptblock]::Create($entry.Value)) -ErrorAction Stop }
            $c = $TaskArgs.Config
            $rows = New-Object 'System.Collections.Generic.List[object]'
            $rows.Add((Test-MegHealthIdentity $c))
            foreach ($row in @(Get-MegCertificateHealth -Thumbprint ([string]$c.CertificateThumbprint))) { $rows.Add($row) }
            foreach ($row in @(Get-MegOutputHealth -Path $TaskArgs.Output)) { $rows.Add($row) }
            $Sync.Status = 'Checking modules and runtime...'
            foreach ($module in 'Microsoft.Graph.Authentication','ExchangeOnlineManagement','Microsoft-Extractor-Suite') {
                $needed = $module -eq 'Microsoft-Extractor-Suite' -or ($module -eq 'Microsoft.Graph.Authentication' -and ($TaskArgs.GraphSelected -or $TaskArgs.UalGraph -or $TaskArgs.Cloud)) -or ($module -eq 'ExchangeOnlineManagement' -and ($TaskArgs.ExoSelected -or $TaskArgs.Cloud))
                try {
                    $found = Get-Module -ListAvailable -Name $module -ErrorAction Stop | Sort-Object Version -Descending | Select-Object -First 1
                    if ($found) { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status 'PASS' -Detail ("Discovered version " + $found.Version + '; discovery only, not import or cmdlet availability.'))) }
                    else { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status $(if ($needed) {'FAIL'} else {'WARN'}) -Detail 'Not discovered in current module paths.')) }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status 'UNVERIFIED' -Detail 'Module discovery failed.')) }
            }
            $pwsh = Get-Command pwsh.exe -ErrorAction SilentlyContinue
            if ($TaskArgs.UalGraph -and -not $pwsh) { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'WARN' -Detail 'PowerShell 7 not found; Graph UAL queries may fail under Windows PowerShell 5.1.')) }
            elseif ($pwsh) { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'UNVERIFIED' -Detail 'PowerShell 7 executable discovered; its version and module compatibility were not independently checked.')) }
            else { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'PASS' -Detail 'Windows PowerShell available; no Graph UAL date selection detected.')) }

            $localOK = -not @($rows | Where-Object { $_.Check -in @('Tenant configuration','Local certificate','Private key','Certificate validity') -and $_.Status -in @('FAIL','UNVERIFIED') }).Count
            if (-not $TaskArgs.Cloud -or -not $localOK) {
                $reason = if (-not $TaskArgs.Cloud) { 'Cloud checks not requested.' } else { 'Local identity or certificate prerequisite not verified.' }
                foreach ($check in 'Graph authentication','Application permissions','Exchange authentication','Exchange audit configuration') { $rows.Add((ConvertTo-MegHealthRow -Check $check -Status 'UNVERIFIED' -Detail $reason)) }
            }
            else {
                $Sync.Status = 'Checking Microsoft Graph...'
                $graphAttempted = $false; $permissionRow = $null
                try {
                    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
                    $graphAttempted = $true
                    Connect-MgGraph -ClientId $c.AppId -TenantId $c.TenantId -CertificateThumbprint $c.CertificateThumbprint -ContextScope Process -NoWelcome -ErrorAction Stop | Out-Null
                    $ctx = Get-MgContext -ErrorAction Stop
                    if (-not $ctx -or $ctx.TenantId -ne $c.TenantId -or $ctx.ClientId -ne $c.AppId -or $ctx.AuthType -ne 'AppOnly') {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'FAIL' -Detail 'Authenticated context does not match the configured app-only identity.'))
                    }
                    else {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'PASS' -Detail 'App-only context matches configured tenant and application.'))
                        try {
                            if (-not $TaskArgs.PermissionData) { throw 'Verifier unavailable.' }
                            foreach ($entry in $TaskArgs.PermissionData.Definitions.GetEnumerator()) { Set-Item -LiteralPath ("Function:\" + $entry.Key) -Value ([scriptblock]::Create($entry.Value)) -ErrorAction Stop }
                            $endpoint = 'https://graph.microsoft.com'
                            $appId = ([guid]$c.AppId).ToString()
                            $read = { param($Uri) Invoke-MgGraphRequest -Method GET -Uri $Uri -ErrorAction Stop }
                            $apps = @(Get-MegGraphPage -Uri "$endpoint/v1.0/applications?%24filter=appId%20eq%20%27$appId%27" -Endpoint $endpoint -ReadRequest $read)
                            $principals = @(Get-MegGraphPage -Uri "$endpoint/v1.0/servicePrincipals?%24filter=appId%20eq%20%27$appId%27" -Endpoint $endpoint -ReadRequest $read)
                            if ($apps.Count -ne 1 -or $principals.Count -ne 1 -or $apps[0].appId -ne $appId -or $principals[0].appId -ne $appId) { throw 'Application lookup ambiguous.' }
                            $report = Test-MegPermissionReadback -TenantId $c.TenantId -ApplicationId $appId -ApplicationObjectId $apps[0].id -ServicePrincipalId $principals[0].id -Endpoint $endpoint -Resources $TaskArgs.PermissionData.Resources
                            $permissionRow = Get-MegPermissionHealth $report
                        }
                        catch { $permissionRow = ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Read-only application permission lookup failed or was denied.' }
                    }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'FAIL' -Detail 'Graph import or certificate authentication failed; no raw credential-bearing error displayed.')) }
                finally {
                    if ($graphAttempted) { try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Graph session cleanup' -Status 'WARN' -Detail 'Disconnect could not be confirmed.')) } }
                }
                if (-not $permissionRow) { $permissionRow = ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Graph identity was not verified.' }
                $rows.Add($permissionRow)
                $Sync.Status = 'Checking Exchange Online...'
                $exoAttempted = $false; $auditRow = $null
                try {
                    Import-Module ExchangeOnlineManagement -ErrorAction Stop
                    $connectArgs = @{ CertificateThumbprint = $c.CertificateThumbprint; AppId = $c.AppId; Organization = $c.PrimaryDomain; CommandName = @('Get-AdminAuditLogConfig'); ShowBanner = $false; ErrorAction = 'Stop' }
                    if ((Get-Command Connect-ExchangeOnline -ErrorAction Stop).Parameters.ContainsKey('DisableWAM')) { $connectArgs.DisableWAM = $true }
                    $exoAttempted = $true
                    Connect-ExchangeOnline @connectArgs | Out-Null
                    $connections = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object { $_.AppId -eq $c.AppId -and $_.TenantID -eq $c.TenantId -and $_.CertificateAuthentication -eq $true -and $_.State -eq 'Connected' })
                    if ($connections.Count -ne 1) {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'UNVERIFIED' -Detail 'Connection identity could not be uniquely confirmed; no audit query issued.'))
                    }
                    else {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'PASS' -Detail 'Connection metadata matches configured tenant and certificate application.'))
                        try {
                            $audit = Get-AdminAuditLogConfig -ErrorAction Stop
                            if ($null -eq $audit.UnifiedAuditLogIngestionEnabled) { throw 'Audit status unavailable.' }
                            $auditRow = if ($audit.UnifiedAuditLogIngestionEnabled -eq $true) { ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'PASS' -Detail 'Read-only query succeeded; UAL ingestion enabled.' } else { ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'WARN' -Detail 'Read-only query succeeded; UAL ingestion not enabled.' }
                        }
                        catch { $auditRow = ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'UNVERIFIED' -Detail 'Read-only audit configuration query failed or was denied.' }
                    }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'FAIL' -Detail 'Exchange import, connection or identity query failed.')) }
                finally {
                    if ($exoAttempted) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null } catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange session cleanup' -Status 'WARN' -Detail 'Disconnect could not be confirmed.')) } }
                }
                if (-not $auditRow) { $auditRow = ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'UNVERIFIED' -Detail 'Exchange identity was not verified.' }
                $rows.Add($auditRow)
            }
            $Sync.Result = @{ Rows = @($rows.ToArray()); Summary = Get-MegHealthSummary -Rows $rows.ToArray(); Tenant = [string]$c.PrimaryDomain; CheckedUtc = [datetime]::UtcNow.ToString('u') }
        }
        catch { $Sync.Error = 'Health check interrupted; no complete result is available.' }
        finally { $Sync.Done = $true }
    } -OnProgress {
        param($Sync)
        if ($Sync.Status) { Set-Status $Sync.Status }
    } -OnComplete {
        param($Sync)
        if ($Sync.Error -or -not $Sync.Result) { $controls.txtHealthSummary.Text = 'UNVERIFIED: health check did not complete.' }
        else {
            $controls.gridHealthResults.ItemsSource = @($Sync.Result.Rows)
            $sum = $Sync.Result.Summary
            $controls.txtHealthSummary.Text = '{0} | {1} | {2} | PASS {3}, WARN {4}, FAIL {5}, UNVERIFIED {6}' -f $sum.Overall,$Sync.Result.Tenant,$Sync.Result.CheckedUtc,$sum.Pass,$sum.Warn,$sum.Fail,$sum.Unverified
        }
        Set-Status ''
    }
})

$controls.btnRefresh.Add_Click({ Update-TenantList })
$controls.cmbTenant.Add_SelectionChanged({ Set-TenantField })
$controls.txtOutputDir.Add_TextChanged({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current output path.' })
$controls.cbHealthCloud.Add_Checked({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current options.' })
$controls.cbHealthCloud.Add_Unchecked({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current options.' })

$controls.btnSelectAll.Add_Click({
    $excludeFromSelectAll = @(
        'cbShowMailboxRules',
        'cbMailboxAuditLog',
        'cbUALClassic',
        'cbEmail','cbAttachment','cbShowEmail',
        'cbSessions','cbMessageIDs',
        'cbShowTransportRules',
        'cbMessageTrace'
    )
    foreach ($key in @($exoCommands.Keys) + @($graphCommands.Keys)) {
        if ($excludeFromSelectAll -contains $key) { continue }
        if ($controls[$key]) { $controls[$key].IsChecked = $true }
    }
})

$controls.btnSelectNone.Add_Click({
    foreach ($key in @($exoCommands.Keys) + @($graphCommands.Keys)) {
        if ($controls[$key]) { $controls[$key].IsChecked = $false }
    }
})

$controls.btnBuild.Add_Click({
    $built = Get-CommandText
    if ($null -ne $built) {
        $script:lastBuildResult = $built
        $controls.txtCommands.Text = $built.Preview
    }
})

$controls.btnExecute.Add_Click({
    if (-not $script:lastBuildResult -or
        (-not $script:lastBuildResult.Graph -and -not $script:lastBuildResult.Exo)) {
        $controls.txtErrors.Text = 'Nothing to execute - click Build Commands first.'
        return
    }

    if ($script:lastBuildResult.TenantId -ne $controls.txtTenantId.Text -or $script:lastBuildResult.AppId -ne $controls.txtAppId.Text -or $script:lastBuildResult.OutputRoot -ne $controls.txtOutputDir.Text -or $script:lastBuildResult.CertificateThumbprint -ne $controls.txtThumbprint.Text -or $script:lastBuildResult.PrimaryDomain -ne $controls.txtDomain.Text) {
        $controls.txtErrors.Text = 'Tenant or output changed. Build Commands again before executing.'
        return
    }

    $windowCount = 0
    if ($script:lastBuildResult.Graph) { $windowCount++ }
    if ($script:lastBuildResult.Exo)   { $windowCount++ }

    $prompt = if ($windowCount -eq 2) {
        'Run Graph and Exchange Online in two separate PowerShell windows in parallel?'
    } else {
        'Run the generated commands in a new PowerShell window?'
    }
    $result = [System.Windows.MessageBox]::Show($prompt, 'Execute',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Question)
    if ($result -ne [System.Windows.MessageBoxResult]::Yes) { return }

    $runStamp = (Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N')

    try {
    if ($script:lastBuildResult.Graph) {
        # Get-UALGraph 400s under Windows PowerShell 5.1: ConvertTo-Json serializes the
        # query dates as "\/Date(ms)\/" which the Graph API rejects. PS7 emits ISO 8601,
        # so prefer pwsh for the Graph window when it is installed.
        $graphPsExe = if (Get-Command pwsh.exe -ErrorAction SilentlyContinue) { 'pwsh.exe' } else { 'powershell.exe' }
        if ($graphPsExe -eq 'powershell.exe' -and $script:lastBuildResult.Graph -match 'Get-UALGraph') {
            $controls.txtWarnings.Text = 'PowerShell 7 (pwsh) not found - Get-UALGraph is known to fail with BadRequest under Windows PowerShell 5.1. Install PowerShell 7 to run UAL Graph searches.'
        }
        $tempGraph = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                     "M365_GUI_Graph_$([guid]::NewGuid().ToString('N')).ps1")
        Set-Content -LiteralPath $tempGraph -Value (Format-StagedCommand -Body $script:lastBuildResult.Graph -Phase 'Graph' -RunStamp $runStamp -CaseReference $controls.txtReportCase.Text -Examiner $controls.txtReportExaminer.Text) -Encoding UTF8 -ErrorAction Stop
        Start-Process $graphPsExe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempGraph)) -ErrorAction Stop
    }
    if ($script:lastBuildResult.Exo) {
        $tempExo = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                   "M365_GUI_EXO_$([guid]::NewGuid().ToString('N')).ps1")
        Set-Content -LiteralPath $tempExo -Value (Format-StagedCommand -Body $script:lastBuildResult.Exo -Phase 'Exo' -RunStamp $runStamp -CaseReference $controls.txtReportCase.Text -Examiner $controls.txtReportExaminer.Text) -Encoding UTF8 -ErrorAction Stop
        Start-Process powershell.exe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempExo)) -ErrorAction Stop
    }
    } catch {
        $controls.txtErrors.Text = "Collection launch failed (a prior phase may already be running): $($_.Exception.Message)"
    }
})

$controls.btnInstall.Add_Click({
    try {
        $tempScript = Join-Path $env:TEMP ("M365_App_Install_{0}.ps1" -f ([guid]::NewGuid().ToString('N')))
        Set-Content -LiteralPath $tempScript -Value $installerScriptText -Encoding UTF8 -ErrorAction Stop

        $argList = @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempScript),
                     '-ConfigRoot',('"{0}"' -f $ConfigRoot.TrimEnd('\')))
        if ($NewCert) { $argList += '-NewCert' }

        Start-Process powershell.exe -ArgumentList $argList -ErrorAction Stop
        $controls.txtErrors.Text = ''
        Set-Status 'Installer launched in a new PowerShell window. Click Refresh when it finishes.'
    }
    catch {
        $controls.txtErrors.Text = "Failed to launch installer window: $($_.Exception.Message)"
    }
})

$controls.btnUninstall.Add_Click({
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtErrors.Text = 'Pick a tenant first.'
        return
    }
    $t = $script:tenantConfigs[$idx]
    if (-not $t.AppId -or -not $t.TenantId -or -not $t.CertificateThumbprint) {
        $controls.txtErrors.Text = 'Selected tenant is missing AppId / TenantId / CertificateThumbprint in its config.'
        return
    }
    $parsedApp = [guid]::Empty
    $parsedTenant = [guid]::Empty
    if (-not [guid]::TryParse($t.AppId, [ref]$parsedApp) -or -not [guid]::TryParse($t.TenantId, [ref]$parsedTenant) -or $t.CertificateThumbprint -notmatch '\A[0-9A-Fa-f]{40}\z') {
        $controls.txtErrors.Text = 'Selected tenant has invalid application ID, tenant ID or certificate thumbprint.'
        return
    }
    $tenantFolder = Join-Path $ConfigRoot $t.FolderName
    $domainLabel  = if ($t.PrimaryDomain) { $t.PrimaryDomain } else { $t.FolderName }

    $confirm = [System.Windows.MessageBox]::Show(
        ("Uninstall the M365 App from tenant '{0}'?`r`n`r`nThis deletes the Azure AD application (AppId {1}).`r`nAll local configuration and evidence in '{2}' will be retained.`r`nCloud deletion cannot be undone." -f $domainLabel, $t.AppId, $tenantFolder),
        'Confirm Uninstall',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Warning)
    if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }

    $appIdLit        = $parsedApp.ToString()
    $tenantIdLit     = $parsedTenant.ToString()
    $thumbLit        = $t.CertificateThumbprint.Replace("'", "''")
    $domainLit       = Format-MegLiteral "Uninstall M365 App - tenant $domainLabel"

    $uninstallScript = @"
`$ErrorActionPreference = 'Continue'
Write-Host '============================================================'
Write-Host $domainLit
Write-Host '============================================================'

try {
    Get-Module Microsoft.Graph* | Remove-Module -Force -ErrorAction SilentlyContinue
    Import-Module Microsoft.Graph.Authentication -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Applications  -Force -ErrorAction Stop
}
catch {
    Write-Host "[ERROR] Failed to import Microsoft.Graph modules: `$(`$_.Exception.Message)" -ForegroundColor Red
    Read-Host 'Press Enter to close'
    return
}

Write-Host 'Connecting to Microsoft Graph (cert auth, app-only)...'
try {
    Connect-MgGraph -ClientId '$appIdLit' -TenantId '$tenantIdLit' -CertificateThumbprint '$thumbLit' -NoWelcome -ErrorAction Stop
    `$context = Get-MgContext -ErrorAction Stop
    if (-not `$context -or `$context.TenantId -ne '$tenantIdLit' -or `$context.ClientId -ne '$appIdLit') { throw 'Authenticated tenant or application mismatch; uninstall aborted.' }
    Write-Host '  [OK] Connected as the application (no user sign-in).' -ForegroundColor Green
}
catch {
    Write-Host "[ERROR] Connect-MgGraph (cert) failed: `$(`$_.Exception.Message)" -ForegroundColor Red
    Write-Host '  Cert auth requires Application.ReadWrite.All consent on the app.' -ForegroundColor Yellow
    Read-Host 'Press Enter to close'
    return
}

Write-Host "Looking up application by AppId $appIdLit..."
try {
    `$appResp = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/applications?`$filter=appId eq ''$appIdLit''' -ErrorAction Stop
    `$targetApps = @(`$appResp.value | Where-Object { `$_.appId -eq '$appIdLit' })
    if (`$targetApps.Count -eq 0) {
        Write-Host '[WARN] No application found with that AppId.' -ForegroundColor Yellow
    }
    elseif (`$targetApps.Count -gt 1) {
        Write-Host "[ABORT] Filter returned `$(`$targetApps.Count) applications for one AppId - refusing to delete (safety guard)." -ForegroundColor Red
    }
    else {
        `$app = `$targetApps[0]
        if (`$app.appId -ne '$appIdLit') {
            Write-Host "[ABORT] App `$(`$app.id) appId mismatch (`$(`$app.appId)) - refusing to delete." -ForegroundColor Red
        }
        else {
            Write-Host "Deleting application object `$(`$app.id)..."
            try {
                Invoke-MgGraphRequest -Method DELETE -Uri "https://graph.microsoft.com/v1.0/applications/`$(`$app.id)" -ErrorAction Stop
                Write-Host "  [OK] Application deleted." -ForegroundColor Green
            }
            catch {
                Write-Host "[ERROR] Application delete failed: `$(`$_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}
catch {
    Write-Host "[ERROR] Application lookup failed: `$(`$_.Exception.Message)" -ForegroundColor Red
}

try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Warning "Graph disconnect failed: `$(`$_.Exception.Message)" }

Write-Host ''
Write-Host 'Local configuration and evidence retained. Review the cloud operation result above.'
Read-Host 'Press Enter to close'
"@

    try {
        $tempScript = Join-Path $env:TEMP ("M365_App_Uninstall_{0}.ps1" -f ([guid]::NewGuid().ToString('N')))
        Set-Content -LiteralPath $tempScript -Value $uninstallScript -Encoding UTF8 -ErrorAction Stop
        Start-Process powershell.exe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempScript)) -ErrorAction Stop
        $controls.txtErrors.Text = ''
        Set-Status "Uninstall launched for '$domainLabel'. Click Refresh when it finishes."
    }
    catch {
        $controls.txtErrors.Text = "Failed to launch uninstall window: $($_.Exception.Message)"
    }
})

$controls.btnSetupSelectAll.Add_Click({
    foreach ($key in $setupItems.Keys) {
        if ($controls[$key]) { $controls[$key].IsChecked = $true }
    }
})

$controls.btnSetupSelectNone.Add_Click({
    foreach ($key in $setupItems.Keys) {
        if ($controls[$key]) { $controls[$key].IsChecked = $false }
    }
})

$controls.btnSetupCheck.Add_Click({ Invoke-SetupAction -Action 'Check' })
$controls.btnSetupInstall.Add_Click({ Invoke-SetupAction -Action 'Install' })
$controls.btnSetupUpdate.Add_Click({ Invoke-SetupAction -Action 'Update' })
$controls.btnSetupUninstall.Add_Click({ Invoke-SetupAction -Action 'Uninstall' })


$controls.btnTestUal.Add_Click({
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtErrors.Text = 'Pick a tenant first.'
        return
    }
    $t = $script:tenantConfigs[$idx]
    if (-not $t.AppId -or -not $t.CertificateThumbprint -or -not $t.PrimaryDomain) {
        $controls.txtErrors.Text = 'Selected tenant is missing AppId / Thumbprint / PrimaryDomain in its config.'
        return
    }

    $controls.txtErrors.Text = ''
    Set-Status "Connecting to Exchange Online for $($t.PrimaryDomain)..."

    Start-AsyncTask `
        -TaskArgs @{
            AppId      = [string]$t.AppId
            Thumbprint = [string]$t.CertificateThumbprint
            Domain     = [string]$t.PrimaryDomain
        } `
        -DisableButtons @('btnTestUal', 'btnUninstall', 'btnRefresh') `
        -Work {
            param($Sync, $TaskArgs)

            # EXO v3 lazy-loads cmdlets on first use; that step writes a progress bar
            # that can block a background runspace. Silence progress so the first
            # cmdlet call (Get-AdminAuditLogConfig) cannot hang on it.
            $ProgressPreference = 'SilentlyContinue'

            try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { $Sync.Log += "Execution policy change failed: $($_.Exception.Message)`r`n" }

            try {
                $Sync.Status = 'Importing ExchangeOnlineManagement...'
                Import-Module ExchangeOnlineManagement -ErrorAction Stop
            }
            catch {
                $Sync.Error = "ExchangeOnlineManagement module not available: $($_.Exception.Message)"
                $Sync.Done = $true
                return
            }

            $connected = $false
            try {
                $Sync.Status = "Connecting to Exchange Online for $($TaskArgs.Domain)..."
                # -CommandName limits cmdlet generation to just what we need, so the
                #   first call doesn't trigger a large auto-module load (the hang point).
                # -DisableWAM avoids the WAM/window-handle path that newer modules
                #   (>=3.9.0) default to, which has no window handle in this runspace.
                Connect-ExchangeOnline -CertificateThumbprint $TaskArgs.Thumbprint -AppId $TaskArgs.AppId -Organization $TaskArgs.Domain -CommandName 'Get-AdminAuditLogConfig' -DisableWAM -ShowBanner:$false -ErrorAction Stop
                $connected = $true
            }
            catch {
                $Sync.Error = "Connect-ExchangeOnline failed: $($_.Exception.Message)"
                $Sync.Done = $true
                return
            }

            try {
                $Sync.Status = 'Querying audit log configuration...'
                $cfg = Get-AdminAuditLogConfig -ErrorAction Stop
                $Sync.Result = @{
                    Domain   = [string]$TaskArgs.Domain
                    Enabled  = [bool]$cfg.UnifiedAuditLogIngestionEnabled
                    OptInRaw = [string]$cfg.UnifiedAuditLogFirstOptInDate
                }
            }
            catch {
                $Sync.Error = "Get-AdminAuditLogConfig failed: $($_.Exception.Message)"
            }
            finally {
                if ($connected) {
                    $Sync.Status = 'Disconnecting...'
                    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop } catch { $Sync.Log += "Exchange disconnect failed: $($_.Exception.Message)`r`n" }
                }
                $Sync.Done = $true
            }
        } `
        -OnProgress {
            param($Sync)
            if ($Sync.Status) { Set-Status $Sync.Status }
        } `
        -OnComplete {
            param($Sync)
            if ($Sync.Log) { $controls.txtWarnings.Text = $Sync.Log }
            if ($Sync.Error) {
                $controls.txtErrors.Text = $Sync.Error
                Set-Status ''
                return
            }
            if (-not $Sync.Result) { Set-Status ''; return }

            $domain  = [string]$Sync.Result.Domain
            $enabled = [bool]$Sync.Result.Enabled
            $statusText = if ($enabled) { 'ENABLED' } else { 'DISABLED' }

            $optInRaw = $Sync.Result.OptInRaw
            $optInDisplay = $null
            if (-not [string]::IsNullOrWhiteSpace([string]$optInRaw)) {
                try {
                    $optInDate = [DateTime]$optInRaw
                    $optInDisplay = $optInDate.ToString('yyyy-MM-dd HH:mm:ss')
                }
                catch {
                    $optInDisplay = [string]$optInRaw
                }
            }

            $msg = if ($enabled) {
                if ($optInDisplay) {
                    "Unified Audit Log is ENABLED for $domain.`r`nFirst opt-in date: $optInDisplay"
                } else {
                    "Unified Audit Log is ENABLED for $domain.`r`nFirst opt-in date: (not recorded)"
                }
            } else {
                $disabledMsg = "Unified Audit Log is DISABLED for $domain."
                if ($optInDisplay) {
                    $disabledMsg += "`r`nPrevious first opt-in date: $optInDisplay"
                }
                $disabledMsg += "`r`n`r`nTo enable, an Exchange admin can run:`r`n  Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled `$true"
                $disabledMsg
            }
            $icon = if ($enabled) { [System.Windows.MessageBoxImage]::Information } else { [System.Windows.MessageBoxImage]::Warning }
            [System.Windows.MessageBox]::Show($msg, 'UAL Status', [System.Windows.MessageBoxButton]::OK, $icon)

            $statusLine = "UAL for ${domain}: $statusText"
            if ($optInDisplay) { $statusLine += " (opt-in: $optInDisplay)" }
            Set-Status $statusLine
        }
})

$controls.btnExit.Add_Click({ $window.Close() })

# Grey/un-grey per-cmdlet option panels as their cmdlet checkboxes change.
# Checked/Unchecked also fire on programmatic changes, so Select Standard /
# Select None need no extra handling.
foreach ($depList in $script:expanderDeps.Values) {
    foreach ($cbName in $depList) {
        if ($controls[$cbName]) {
            $controls[$cbName].Add_Checked({ Update-ExpanderState })
            $controls[$cbName].Add_Unchecked({ Update-ExpanderState })
        }
    }
}

$controls.cbUalAll.Add_Checked({ Update-UalRangeFieldState })
$controls.cbUalAll.Add_Unchecked({ Update-UalRangeFieldState })

$window.Add_Closing({
    if ($script:AsyncJob) {
        $script:AsyncTimer.Stop()
        try { $script:AsyncJob.PowerShell.Stop() } catch { Write-Warning "Background task stop failed: $($_.Exception.Message)" }
        try { $script:AsyncJob.Runspace.Close() } catch { Write-Warning "Background runspace close failed: $($_.Exception.Message)" }
        $script:AsyncJob = $null
    }
})

# ----------------------------------------
# Temp script cleanup
# ----------------------------------------
# Execute / Install / Uninstall write generated .ps1 files to %TEMP% and launch
# them in separate -NoExit windows, so they can't be deleted inline. Sweep
# leftovers from previous runs at startup. The age guard avoids deleting a file
# that a window just launched (or a concurrent GUI instance) may still be reading.
function Remove-StaleTempScript {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Low')]
    param()
    $patterns = @(
        'M365_GUI_Graph_*.ps1',
        'M365_GUI_EXO_*.ps1',
        'M365_App_Install_*.ps1',
        'M365_App_Uninstall_*.ps1'
    )
    $cutoff = (Get-Date).AddMinutes(-10)
    foreach ($pattern in $patterns) {
        Get-ChildItem -Path $env:TEMP -Filter $pattern -File -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt $cutoff } |
            ForEach-Object { if ($PSCmdlet.ShouldProcess($_.FullName, "Remove stale temporary script")) { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue } }
    }
}

# Keep new validation messages visible even when the user collapsed the panel.
foreach ($name in 'txtErrors','txtWarnings') {
    $controls[$name].Add_TextChanged({
        if (-not [string]::IsNullOrWhiteSpace($this.Text)) { $controls.expValidation.IsExpanded = $true }
    })
}

# ----------------------------------------
# Initial state
# ----------------------------------------
Remove-StaleTempScript
$script:tenantConfigs = @()
Update-TenantList
Update-ExpanderState
Update-UalRangeFieldState

[void]$window.ShowDialog()
 -or -not [decimal]::TryParse($Value, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$number) -or $number -lt 0.1) {
        throw 'Interval must be at least 0.1 decimal minutes (use a dot).'
    }
    if ($number -gt 525600) { throw 'Interval must not exceed 525600 minutes.' }
    $number.ToString([Globalization.CultureInfo]::InvariantCulture)
}

function ConvertTo-MegUalResultLimit {
    param([string]$Value)
    $number = [int](ConvertTo-MegPositiveInteger $Value)
    if ($number -gt 5000) { throw 'Result limit must be between 1 and 5000.' }
    [string]$number
}

function Get-MegUalDateTail {
    param($Range)
    if (-not $Range) { return '' }
    $startArg = if ($Range.IsExpr) { $Range.Start } else { Format-MegLiteral $Range.Start }
    $tail = " -StartDate $startArg"
    if ($Range.End) { $tail += " -EndDate $(Format-MegLiteral $Range.End)" }
    $tail
}

function Get-MegUalUtcDay {
    param([datetime]$Day, [switch]$End, [datetime]$Now = [datetime]::UtcNow)
    $utc = [datetime]::SpecifyKind($Day.Date, [DateTimeKind]::Utc)
    if ($End) {
        if ($utc -gt $Now) { throw 'End date cannot be in the future.' }
        $utc = $utc.AddDays(1).AddSeconds(-1)
        if ($utc -gt $Now) { $utc = $Now }
    }
    $utc.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
}

function Get-CmdletOwnFlag {
    param([string]$Cmdlet)

    $sb = New-Object System.Text.StringBuilder

    switch ($Cmdlet) {
        'Get-UAL' {
            $g = $controls.cmbUalClassicGroup.SelectedItem
            if ($g -and $g.Content) { [void]$sb.Append(" -Group $(Format-MegLiteral ($g.Content))") }
            $recordTypes = Split-MultiValue $controls.txtUalClassicRecordType.Text
            if ($recordTypes.Count -gt 0)                 { [void]$sb.Append(" -RecordType $(Format-PsArray $recordTypes)") }
            $operations = Split-MultiValue $controls.txtUalClassicOperation.Text -CommaOnly
            if ($operations.Count -gt 0)                  { [void]$sb.Append(" -Operations $(Format-PsArray $operations)") }
            if ($controls.txtUalClassicIp.Text)           { [void]$sb.Append(" -IPAddresses $(Format-MegLiteral ($controls.txtUalClassicIp.Text))") }
            if ($controls.txtUalClassicObjectIds.Text)    { [void]$sb.Append(" -ObjectIDs $(Format-MegLiteral ($controls.txtUalClassicObjectIds.Text))") }
            if ($controls.txtUalClassicInterval.Text)     { [void]$sb.Append(" -Interval $(ConvertTo-MegPositiveInteger ($controls.txtUalClassicInterval.Text))") }
            if ($controls.txtUalClassicTargetEvents.Text) { [void]$sb.Append(" -TargetEventsPerWindow $(ConvertTo-MegPositiveInteger ($controls.txtUalClassicTargetEvents.Text))") }
            if ($controls.cbUalClassicAuditDataOnly.IsChecked) { [void]$sb.Append(' -AuditDataOnly') }
        }
        'Get-Email' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid)                                    { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
            if ($controls.txtEmailInputFile.Text)         { [void]$sb.Append(" -inputFile $(Format-MegLiteral ($controls.txtEmailInputFile.Text))") }
            if ($controls.cbEmailAttachment.IsChecked)        { [void]$sb.Append(' -Attachment') }
            if ($controls.cbEmailDownloadDuplicates.IsChecked){ [void]$sb.Append(' -DownloadDuplicates') }
        }
        'Get-Attachment' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid) { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
        }
        'Show-Email' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid) { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
        }
        'Get-Sessions' {
            # Module compares -IP with -eq against ClientIPAddress: single IP only
            $ips = Split-MultiValue $controls.txtMailItemsIp.Text
            if ($ips.Count -gt 0) { [void]$sb.Append(" -IP $(Format-MegLiteral ($ips[0]))") }
        }
        'Get-MessageIDs' {
            $ips = Split-MultiValue $controls.txtMailItemsIp.Text
            if ($ips.Count -gt 0)                    { [void]$sb.Append(" -IP $(Format-MegLiteral ($ips[0]))") }
            if ($controls.txtMailItemsSessions.Text) { [void]$sb.Append(" -Sessions $(Format-MegLiteral ($controls.txtMailItemsSessions.Text))") }
            $d = $controls.cmbMailItemsDownload.SelectedItem
            if ($d -and $d.Content -eq 'Yes') { [void]$sb.Append(' -Download') }
        }
        'Get-GraphEntraSignInLogs' {
            $eventTypes = Split-MultiValue $controls.txtEntraEventTypes.Text
            if ($eventTypes.Count -gt 0) { [void]$sb.Append(" -EventTypes $(Format-PsArray $eventTypes)") }
        }
        'Get-GraphEntraAuditLogs' {
            if ($controls.cbEntraAuditAll.IsChecked) { [void]$sb.Append(' -All') }
        }
        'Get-MFA' {
            if ($controls.cbMfaIncludePhone.IsChecked) { [void]$sb.Append(' -IncludePhoneNumbers') }
        }
        'Get-AllRoleActivity' {
            if ($controls.cbRolesIncludeEmpty.IsChecked) { [void]$sb.Append(' -IncludeEmptyRoles') }
        }
        'Get-SecureScore' {
            $c = $controls.cmbSecScoreCategory.SelectedItem; if ($c -and $c.Content) { [void]$sb.Append(" -Category $(Format-MegLiteral ($c.Content))") }
            $s = $controls.cmbSecScoreService.SelectedItem;  if ($s -and $s.Content) { [void]$sb.Append(" -Service $(Format-MegLiteral ($s.Content))") }
            $f = $controls.cmbSecScoreStatus.SelectedItem;   if ($f -and $f.Content) { [void]$sb.Append(" -StatusFilter $(Format-MegLiteral ($f.Content))") }
        }
        'Get-SecurityAlerts' {
            if ($controls.txtSecAlertId.Text)       { [void]$sb.Append(" -AlertId $(Format-MegLiteral ($controls.txtSecAlertId.Text))") }
            if ($controls.txtSecAlertDaysBack.Text) { [void]$sb.Append(" -DaysBack $(ConvertTo-MegPositiveInteger ($controls.txtSecAlertDaysBack.Text))") }
            if ($controls.txtSecAlertFilter.Text)   { [void]$sb.Append(" -Filter $(Format-MegLiteral ($controls.txtSecAlertFilter.Text))") }
        }
    }

    $sb.ToString()
}

function Test-CmdletPrerequisite {
    param([string]$Cmdlet)

    switch ($Cmdlet) {
        { $_ -in 'Get-Email', 'Get-Attachment', 'Show-Email' } {
            # Match what Get-CmdletOwnFlag will actually emit, not the raw textbox
            $imidSet = [bool](Format-InternetMessageId $controls.txtEmailInternetMessageId.Text)
            if ($Cmdlet -eq 'Get-Email') {
                # -inputFile is a Get-Email-only alternative to -InternetMessageId
                if (-not $imidSet -and -not $controls.txtEmailInputFile.Text.Trim()) { return "$Cmdlet skipped - set -InternetMessageId or -inputFile on the Email Options tab." }
            }
            elseif (-not $imidSet) { return "$Cmdlet skipped - set -InternetMessageId on the Email Options tab." }
            if ((Split-MultiValue $controls.txtGlobalUserId.Text).Count -eq 0) { return "$Cmdlet skipped - the module requires -UserIds; set the Global Options -UserIds field." }
        }
    }
    return $null
}

function Get-UalOptionFlag {
    $sb = New-Object System.Text.StringBuilder

    # [string[]] parameters on Get-UALGraph - must be PS arrays, not comma-joined strings
    $arrayInputs = @(
        @{ Param = 'IpAddress';  Ctl = 'txtUalIp' }
        @{ Param = 'RecordType'; Ctl = 'txtUalRecordType' }
        @{ Param = 'ObjectIDs';  Ctl = 'txtUalObjectId' }
    )
    foreach ($i in $arrayInputs) {
        $vals = Split-MultiValue $controls[$i.Ctl].Text
        if ($vals.Count -gt 0) { [void]$sb.Append(" -$($i.Param) $(Format-PsArray $vals)") }
    }

    # [string] parameters - single value
    $stringInputs = @(
        @{ Param = 'Service';     Ctl = 'txtUalService' }
        @{ Param = 'Keyword';     Ctl = 'txtUalKeyword' }
    )
    foreach ($i in $stringInputs) {
        $val = $controls[$i.Ctl].Text
        if ($val) { [void]$sb.Append(" -$($i.Param) $(Format-MegLiteral $val)") }
    }

    $maxEvents = $controls.txtUalMaxEvents.Text
    if ($controls.cbUalSplitFiles.IsChecked -and $maxEvents) { [void]$sb.Append(" -MaxEventsPerFile $(ConvertTo-MegPositiveInteger $maxEvents)") }

    if ($controls.cbUalSplitFiles.IsChecked) { [void]$sb.Append(' -SplitFiles') }
    if ($controls.cbUalUseV1.IsChecked)      { [void]$sb.Append(' -UseV1') }

    $sb.ToString()
}

# Reporting helpers are embedded verbatim in generated collection scripts.
function Protect-MegReportText {
    param([string]$Text)
    if ($Text -match '(?i)(?:\bauthorization\s*[:=]|\bbearer\s+\S|\b(?:access[_ -]?token|refresh[_ -]?token|id[_ -]?token|client[_ -]?secret|client[_ -]?assertion|password|proof)\s*["'']?\s*[:=]|-----BEGIN (?:[A-Z0-9]+ )*PRIVATE KEY-----|eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+)') { return '[REDACTED]' }
    $Text -replace '[\x00-\x1F\x7F\u0085\u2028\u2029]', ' '
}

function Get-MegReportOutput {
    param([string]$Path)
    $count = 0; [long]$bytes = 0; $complete = $true
    try {
        $pending = New-Object 'System.Collections.Generic.Stack[string]'
        $root = Get-Item -LiteralPath $Path -ErrorAction Stop
        if (-not $root.PSIsContainer -or ($root.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Output root is not an ordinary directory.' }
        $pending.Push($root.FullName)
        while ($pending.Count) {
            foreach ($item in @(Get-ChildItem -LiteralPath $pending.Pop() -Force -ErrorAction Stop)) {
                if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { $complete = $false; continue }
                if ($item.PSIsContainer) { $pending.Push($item.FullName) }
                else { $count++; $bytes += $item.Length }
            }
        }
    } catch { $complete = $false }
    [pscustomobject]@{ FileCount = $count; Bytes = $bytes; EnumerationComplete = $complete }
}

function Write-MegCollectionReport {
    param([string]$Path, [object]$Report)
    $json = $Report | ConvertTo-Json -Depth 12 -ErrorAction Stop
    $encoded = [System.Net.WebUtility]::HtmlEncode($json)
    $html = '<!doctype html><html lang="en"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src ''none''; style-src ''unsafe-inline''"><title>M.E.G. Collection Summary</title><style>body{font:16px Segoe UI,Arial,sans-serif;max-width:1000px;margin:40px auto;padding:20px;color:#233044}pre{white-space:pre-wrap;overflow-wrap:anywhere;background:#f1f4f8;padding:20px;border-radius:8px}h1{color:#183653}</style></head><body><h1>M.E.G. Collection Summary</h1><p>Execution observations only. No evidence completeness or integrity certification.</p><pre>' + $encoded + '</pre></body></html>'
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    foreach ($entry in @(@{Name='Collection_Summary.json';Content=$json},@{Name='Collection_Summary.html';Content=$html})) {
        $file = Join-Path $Path $entry.Name
        $stream = [IO.File]::Open($file,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
        try {
            $writer = New-Object System.IO.StreamWriter($stream,$utf8)
            try { $writer.Write($entry.Content); $writer.Flush() } finally { $writer.Dispose() }
        } finally { $stream.Dispose() }
    }
}

function Add-WrappedCmdlet {
    param(
        [System.Text.StringBuilder]$Sb,
        [string]$Label,
        [string]$Line,
        [System.Text.StringBuilder]$PreviewSb
    )
    $labelEsc = Format-MegLiteral $Label
    $requestEsc = Format-MegLiteral (Protect-MegReportText $Line)
    $reportLabel = Format-MegLiteral (Protect-MegReportText $Label)
    [void]$Sb.AppendLine("if (`$null -eq `$script:megCommandResults) { `$script:megCommandResults = @() }")
    [void]$Sb.AppendLine("# MEG-REPORT-COMMAND")
    [void]$Sb.AppendLine("`$megCommandStart = [datetime]::UtcNow")
    [void]$Sb.AppendLine("`$megCommandStatus = 'CompletedWithoutReportedError'")
    [void]$Sb.AppendLine("try {")
    [void]$Sb.AppendLine("    Write-Host ('[RUN] ' + $reportLabel) -ForegroundColor Cyan")
    [void]$Sb.AppendLine("    $Line")
    [void]$Sb.AppendLine("} catch {")
    [void]$Sb.AppendLine("    `$megCommandStatus = 'Failed'")
    [void]$Sb.AppendLine("    `$script:m365Failures += $labelEsc")
    [void]$Sb.AppendLine("    Write-Host ('[ERROR] ' + $reportLabel + ' : command raised an error; raw diagnostic omitted') -ForegroundColor Red")
    [void]$Sb.AppendLine("} finally {")
    [void]$Sb.AppendLine("    `$megCommandEnd = [datetime]::UtcNow")
    [void]$Sb.AppendLine("    `$script:megCommandResults += [pscustomobject]@{ Command = $reportLabel; Requested = $requestEsc; Status = `$megCommandStatus; StartedUtc = `$megCommandStart.ToString('o'); EndedUtc = `$megCommandEnd.ToString('o'); DurationSeconds = [math]::Round((`$megCommandEnd - `$megCommandStart).TotalSeconds,3); Error = if (`$megCommandStatus -eq 'Failed') { 'Command raised an error; raw diagnostic omitted.' } else { `$null } }")
    [void]$Sb.AppendLine("}")
    [void]$Sb.AppendLine("")

    if ($PreviewSb) {
        [void]$PreviewSb.AppendLine($Line)
        [void]$PreviewSb.AppendLine("")
    }
}

function Get-CommandText {
    $appId      = $controls.txtAppId.Text
    $tenantId   = $controls.txtTenantId.Text
    $thumbprint = $controls.txtThumbprint.Text
    $domain     = $controls.txtDomain.Text
    $userId     = $controls.txtGlobalUserId.Text
    $userList   = Split-MultiValue $userId
    $outputRoot = $controls.txtOutputDir.Text

    $errs = @()
    $warns = @()
    if (-not $appId)      { $errs += 'No App ID - pick a tenant first.' }
    if (-not $tenantId)   { $errs += 'No Tenant ID - pick a tenant first.' }
    if (-not $thumbprint) { $errs += 'No certificate thumbprint - pick a tenant first.' }
    if (-not $domain)     { $errs += 'No primary domain - pick a tenant first.' }
    if (-not $outputRoot) { $errs += 'Output directory is required.' }

    $exoSelected   = Get-SelectedCommand -Map $exoCommands
    $graphSelected = Get-SelectedCommand -Map $graphCommands

    $ualRange = $null
    $startDt  = $controls.dpUalStart.SelectedDate
    $endDt    = $controls.dpUalEnd.SelectedDate
    $daysRaw  = if ($controls.txtUalDaysBack.Text) { $controls.txtUalDaysBack.Text.Trim() } else { '' }
    $pullAll  = [bool]$controls.cbUalAll.IsChecked

    if ($pullAll) {
        $ualRange = [pscustomobject]@{
            Start  = '(Get-Date).ToUniversalTime().AddDays(-365).ToString("yyyy-MM-ddTHH:mm:ssZ")'
            End    = $null
            Label  = 'PullAll365Days'
            IsExpr = $true
        }
    }
    elseif ($startDt -or $endDt) {
        if (-not $startDt) {
            $errs += 'UAL: Start date required when End date is set.'
        }
        else {
            $effectiveEnd = if ($endDt) { $endDt } else { Get-Date }
            if ($effectiveEnd -lt $startDt) {
                $errs += 'UAL: End date must be >= Start date.'
            }
            else {
                $ualRange = [pscustomobject]@{
                    Start  = $startDt.ToString("yyyy-MM-dd")
                    End    = if ($endDt) { $endDt.ToString("yyyy-MM-dd") } else { $null }
                    Label  = "$($startDt.ToString('yyyyMMdd'))-$(if ($endDt) { $endDt.ToString('yyyyMMdd') } else { 'now' })"
                    IsExpr = $false
                }
            }
        }
    }
    elseif ($daysRaw) {
        $n = 0
        if (-not [int]::TryParse($daysRaw, [ref]$n) -or $n -le 0) {
            $errs += "UAL: 'Last N days' must be a positive integer (got '$daysRaw')."
        }
        else {
            $ualRange = [pscustomobject]@{
                Start  = "(Get-Date).ToUniversalTime().AddDays(-$n).ToString(`"yyyy-MM-ddTHH:mm:ssZ`")"
                End    = $null
                Label  = "Last${n}Days"
                IsExpr = $true
            }
        }
    }

    $quickUal = [bool]$controls.cbUALTriage.IsChecked
    if ($quickUal) {
        if (-not $ualRange) { $errs += 'Quick UAL: select a date range or last N days.' }
        if ($controls.txtUalIp.Text.Trim() -or $controls.txtUalService.Text.Trim() -or $controls.txtUalKeyword.Text.Trim() -or $controls.txtUalRecordType.Text.Trim() -or $controls.txtUalObjectId.Text.Trim()) {
            $errs += 'Quick UAL does not support Graph IP, service, keyword, record type or object ID filters. Clear those filters or uncheck Quick UAL.'
        }
        if ($controls.cmbGlobalOutput.SelectedItem.Content -eq 'JSONL') { $errs += 'Quick UAL supports CSV, JSON or SOF-ELK, not JSONL.' }
        $warns += 'Quick UAL is limited to 5000 results per operation; upstream can log errors without throwing. Review logs and use full UAL for exhaustive acquisition.'
    }

    if (-not $exoSelected -and -not $graphSelected -and -not $ualRange) {
        $warns += 'No log collections selected.'
    }

    $mailItemIps = Split-MultiValue $controls.txtMailItemsIp.Text
    if ($mailItemIps.Count -gt 1 -and (@('Get-Sessions','Get-MessageIDs') | Where-Object { $exoSelected -contains $_ })) {
        $warns += "Get-Sessions/Get-MessageIDs -IP accepts a single IP only; using the first ($($mailItemIps[0]))."
    }

    $maxEventsRaw = $controls.txtUalMaxEvents.Text.Trim()
    if ($ualRange -and -not $quickUal -and $controls.cbUalSplitFiles.IsChecked -and $maxEventsRaw) {
        $maxEventsVal = 0
        if (-not [int]::TryParse($maxEventsRaw, [ref]$maxEventsVal) -or $maxEventsVal -le 0) {
            $errs += "UAL: MaxEventsPerFile must be a single positive integer (got '$maxEventsRaw')."
        }
    }

    $numericInputs = @()
    if ($exoSelected -contains 'Get-UAL') {
        $numericInputs += @{ Label = 'UAL Interval'; Value = $controls.txtUalClassicInterval.Text }
        $numericInputs += @{ Label = 'UAL TargetEventsPerWindow'; Value = $controls.txtUalClassicTargetEvents.Text }
    }
    if ($graphSelected -contains 'Get-SecurityAlerts') {
        $numericInputs += @{ Label = 'Security alerts DaysBack'; Value = $controls.txtSecAlertDaysBack.Text }
    }
    foreach ($entry in $numericInputs) {
        if ($entry.Value) {
            try { $null = ConvertTo-MegPositiveInteger $entry.Value }
            catch { $errs += "$($entry.Label): enter a positive integer." }
        }
    }

    $controls.txtErrors.Text = ($errs -join [Environment]::NewLine)
    if ($errs.Count -gt 0) {
        $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
        return $null
    }

    $graphSb        = New-Object System.Text.StringBuilder
    $exoSb          = New-Object System.Text.StringBuilder
    $graphPreviewSb = New-Object System.Text.StringBuilder
    $exoPreviewSb   = New-Object System.Text.StringBuilder

    if ($graphSelected.Count -gt 0 -or ($ualRange -and -not $quickUal)) {
        $connectLine = "Connect-MgGraph -ClientId $(Format-MegLiteral $appId) -TenantId $(Format-MegLiteral $tenantId) -CertificateThumbprint $(Format-MegLiteral $thumbprint) -NoWelcome"
        [void]$graphSb.AppendLine($connectLine)
        [void]$graphSb.AppendLine('')
        [void]$graphPreviewSb.AppendLine($connectLine)
        [void]$graphPreviewSb.AppendLine('')
        foreach ($cmd in $graphSelected) {
            $skip = Test-CmdletPrerequisite -Cmdlet $cmd
            if ($skip) { $warns += $skip; continue }
            $own = Get-CmdletOwnFlag -Cmdlet $cmd
            $caps = $script:cmdletCapabilities[$cmd]
            if ($script:cmdletUserIdsFormat[$cmd] -eq 'Single' -and $caps -contains 'UserIds' -and $userList.Count -gt 1) {
                # Module only accepts one user for this cmdlet - emit one command per user
                $gNoUser = Get-GlobalFlag -Cmdlet $cmd -SkipCaps 'UserIds'
                foreach ($u in $userList) {
                    Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label "$cmd ($u)" -Line "$cmd -UserIds $(Format-MegLiteral $u)$gNoUser$own"
                }
            }
            else {
                $g = Get-GlobalFlag -Cmdlet $cmd
                Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label $cmd -Line "$cmd$g$own"
            }
        }
        if ($ualRange -and -not $quickUal) {
            $globalFlag = Get-GlobalFlag -Cmdlet 'Get-UALGraph'
            $ualFlags = Get-UalOptionFlag
            $customOpsList = Split-MultiValue $controls.txtUalOperations.Text -CommaOnly
            $opsTail = if ($customOpsList.Count -gt 0) { " -Operations $(Format-PsArray $customOpsList)" } else { '' }
            $startArg = if ($ualRange.IsExpr) { $ualRange.Start } else { "$(Format-MegLiteral ($ualRange.Start))" }
            $ualLine  = "Get-UALGraph -SearchName SearchName-UAL-$($ualRange.Label) -StartDate $startArg"
            if ($ualRange.End) { $ualLine += " -EndDate $(Format-MegLiteral ($ualRange.End))" }
            $ualLine += $globalFlag + $ualFlags + $opsTail
            Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label "Get-UALGraph $($ualRange.Label)" -Line $ualLine
        }
        [void]$graphSb.AppendLine('')
        [void]$graphSb.AppendLine('Disconnect-MgGraph')
        [void]$graphPreviewSb.AppendLine('')
        [void]$graphPreviewSb.AppendLine('Disconnect-MgGraph')
    }

    if ($exoSelected.Count -gt 0 -or ($quickUal -and $ualRange)) {
        $exoConnect = "Connect-ExchangeOnline -CertificateThumbprint $(Format-MegLiteral $thumbprint) -AppId $(Format-MegLiteral $appId) -Organization $(Format-MegLiteral $domain)"
        [void]$exoSb.AppendLine($exoConnect)
        [void]$exoSb.AppendLine('')
        [void]$exoPreviewSb.AppendLine($exoConnect)
        [void]$exoPreviewSb.AppendLine('')
        foreach ($cmd in $exoSelected) {
            $skip = Test-CmdletPrerequisite -Cmdlet $cmd
            if ($skip) { $warns += $skip; continue }
            $own = Get-CmdletOwnFlag -Cmdlet $cmd
            $caps = $script:cmdletCapabilities[$cmd]
            $dateTail = if ($cmd -eq 'Get-MessageTraceLog' -and $userList.Count -gt 0) {
                ' -StartDate (Get-Date).AddDays(-90) -EndDate (Get-Date)'
            } else { '' }
            if ($script:cmdletUserIdsFormat[$cmd] -eq 'Single' -and $caps -contains 'UserIds' -and $userList.Count -gt 1) {
                # Module only accepts one user for this cmdlet - emit one command per user
                $gNoUser = Get-GlobalFlag -Cmdlet $cmd -SkipCaps 'UserIds'
                foreach ($u in $userList) {
                    Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label "$cmd ($u)" -Line "$cmd -UserIds $(Format-MegLiteral $u)$gNoUser$own$dateTail"
                }
            }
            else {
                $g = Get-GlobalFlag -Cmdlet $cmd
                Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label $cmd -Line "$cmd$g$own$dateTail"
            }
        }
        [void]$exoSb.AppendLine('')
        if ($quickUal -and $ualRange) {
            $quickOps = Split-MultiValue $controls.txtUalOperations.Text -CommaOnly
            if ($quickOps.Count -eq 0) { $quickOps = Split-MultiValue $ualOperationsListText -CommaOnly }
            $startArg = if ($ualRange.IsExpr) { $ualRange.Start } else { "$(Format-MegLiteral ($ualRange.Start))" }
            $quickLine = "Get-QuickUALOperations -Operations $(Format-PsArray $quickOps) -StartDate $startArg -MaxResults 5000"
            if ($ualRange.End) { $quickLine += " -EndDate $(Format-MegLiteral ($ualRange.End))" }
            $quickLine += Get-GlobalFlag -Cmdlet 'Get-QuickUALOperations'
            Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label 'Quick UAL (limited triage; completeness unverified)' -Line $quickLine
        }
        [void]$exoSb.AppendLine('Disconnect-ExchangeOnline -Confirm:$false')
        [void]$exoPreviewSb.AppendLine('')
        [void]$exoPreviewSb.AppendLine('Disconnect-ExchangeOnline -Confirm:$false')
    }

    $previewSb = New-Object System.Text.StringBuilder
    if ($graphPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('# --- Graph window ---')
        [void]$previewSb.Append($graphPreviewSb.ToString())
    }
    if ($graphPreviewSb.Length -gt 0 -and $exoPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('')
    }
    if ($exoPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('# --- EXO window ---')
        [void]$previewSb.Append($exoPreviewSb.ToString())
    }

    $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
    [pscustomobject]@{
        Preview = $previewSb.ToString()
        TenantId = $tenantId
        AppId = $appId
        OutputRoot = $outputRoot
        CertificateThumbprint = $thumbprint
        PrimaryDomain = $domain
        Graph   = $graphSb.ToString()
        Exo     = $exoSb.ToString()
    }
}

function Format-StagedCommand {
    param(
        [string]$Body,
        [ValidateSet('Graph','Exo')][string]$Phase = 'Graph',
        [string]$RunStamp,
        [string]$CaseReference = '',
        [string]$Examiner = ''
    )

    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0) { return $Body }
    $tenantDir     = Join-Path $ConfigRoot $script:tenantConfigs[$idx].FolderName
    $tenantDirLit  = Format-MegLiteral $tenantDir
    $outputRootLit = Format-MegLiteral $controls.txtOutputDir.Text
    if (-not $RunStamp) { $RunStamp = Get-Date -Format 'yyyyMMdd_HHmmss' }

    $modules = if ($Phase -eq 'Graph') {
        @('Microsoft.Graph.Authentication','Microsoft-Extractor-Suite')
    } else {
        @('ExchangeOnlineManagement','Microsoft-Extractor-Suite')
    }
    $moduleList = ($modules | ForEach-Object { "'$_'" }) -join ','

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("`$Host.UI.RawUI.WindowTitle = 'M365 GUI - $Phase'")
    [void]$sb.AppendLine("`$ErrorActionPreference = 'Stop'")
    foreach ($helper in 'Get-MegReportOutput','Write-MegCollectionReport','Protect-MegReportText') {
        [void]$sb.AppendLine("function $helper {")
        [void]$sb.AppendLine((Get-Command $helper -CommandType Function).Definition)
        [void]$sb.AppendLine('}')
    }
    [void]$sb.AppendLine("`$megPhaseStart = [datetime]::UtcNow")
    [void]$sb.AppendLine("`$script:megCommandResults = @()")
    $plannedCount = [regex]::Matches($Body, '(?m)^# MEG-REPORT-COMMAND\r?$').Count
    [void]$sb.AppendLine("try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { Write-Warning `"Execution policy change failed: `$(`$_.Exception.Message)`" }")
    [void]$sb.AppendLine("if (`$PSVersionTable.PSEdition -eq 'Core') {")
    [void]$sb.AppendLine("    # Make Windows PowerShell CurrentUser modules visible when running under pwsh")
    [void]$sb.AppendLine("    `$winPsUserModules = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WindowsPowerShell\Modules'")
    [void]$sb.AppendLine("    if ((Test-Path `$winPsUserModules) -and `$env:PSModulePath -notlike `"*`$winPsUserModules*`") { `$env:PSModulePath += ';' + `$winPsUserModules }")
    [void]$sb.AppendLine("}")
    [void]$sb.AppendLine("`$runStamp   = $(Format-MegLiteral $RunStamp)")
    [void]$sb.AppendLine("`$tenantDir  = $tenantDirLit")
    [void]$sb.AppendLine("`$outputRoot = $outputRootLit")
    [void]$sb.AppendLine("`$stagingDir = Join-Path `$tenantDir ('_staging\' + `$runStamp + '_$Phase')")
    [void]$sb.AppendLine("`$finalDir   = Join-Path `$outputRoot (`$runStamp + '\$Phase')")
    [void]$sb.AppendLine("if (Test-Path -LiteralPath `$stagingDir -ErrorAction Stop) { throw `"Staging directory already exists: `$stagingDir`" }")
    [void]$sb.AppendLine("New-Item -ItemType Directory -Path `$stagingDir -ErrorAction Stop | Out-Null")
    [void]$sb.AppendLine("New-Item -ItemType Directory -Path `$finalDir   -Force | Out-Null")
    [void]$sb.AppendLine("`$script:m365Failures = @()")
    [void]$sb.AppendLine("try {")
    [void]$sb.AppendLine("foreach (`$m in $moduleList) {")
    [void]$sb.AppendLine("    try { Import-Module `$m -ErrorAction Stop } catch { Write-Host `"[ERROR] Could not import `$m; raw diagnostic omitted.`" -ForegroundColor Red; throw }")
    [void]$sb.AppendLine("}")
    [void]$sb.AppendLine("Set-Location -LiteralPath `$stagingDir -ErrorAction Stop")
    [void]$sb.Append($Body)
    [void]$sb.AppendLine("} catch {")
    [void]$sb.AppendLine("    `$script:m365Failures += 'Phase initialization or cleanup'")
    [void]$sb.AppendLine("    Write-Host '[ERROR] Phase failed; raw diagnostic omitted.' -ForegroundColor Red")
    [void]$sb.AppendLine("} finally {")
    [void]$sb.AppendLine("    try {")
    [void]$sb.AppendLine("    Set-Location -LiteralPath `$tenantDir -ErrorAction Stop")
    [void]$sb.AppendLine("    foreach (`$item in @(Get-ChildItem -LiteralPath `$stagingDir -Force -ErrorAction Stop)) {")
    [void]$sb.AppendLine("        `$destination = Join-Path `$finalDir `$item.Name")
    [void]$sb.AppendLine("        if (Test-Path -LiteralPath `$destination -ErrorAction Stop) { throw `"Evidence destination already exists: `$destination`" }")
    [void]$sb.AppendLine("        Move-Item -LiteralPath `$item.FullName -Destination `$destination -ErrorAction Stop")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    if (Get-ChildItem -LiteralPath `$stagingDir -Force -ErrorAction Stop) {")
    [void]$sb.AppendLine("        Write-Host `"[WARN] Some files could not be moved and remain in: `$stagingDir`" -ForegroundColor Yellow")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Evidence transfer incomplete'")
    [void]$sb.AppendLine("    } else {")
    [void]$sb.AppendLine("        [System.IO.Directory]::Delete(`$stagingDir, `$false)")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    } catch {")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Evidence transfer failed'")
    [void]$sb.AppendLine("        Write-Host `"[ERROR] Evidence transfer failed; inspect staging directory `$stagingDir. Raw diagnostic omitted.`" -ForegroundColor Red")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    try {")
    [void]$sb.AppendLine("        `$megOutput = Get-MegReportOutput -Path `$finalDir")
    [void]$sb.AppendLine("        if (-not `$megOutput.EnumerationComplete) { `$script:m365Failures += 'Output enumeration incomplete' }")
    [void]$sb.AppendLine("        if (`$script:megCommandResults.Count -lt $plannedCount) { `$script:m365Failures += 'Not all planned commands attempted' }")
    [void]$sb.AppendLine("        `$megEnd = [datetime]::UtcNow")
    [void]$sb.AppendLine("        `$megReport = [ordered]@{ SchemaVersion = 1; ToolVersion = '$script:MegVersion'; CollectionId = `$runStamp; Phase = '$Phase'; CaseReference = $(Format-MegLiteral (Protect-MegReportText $CaseReference)); Examiner = $(Format-MegLiteral (Protect-MegReportText $Examiner)); ConfiguredTenantId = $(Format-MegLiteral ([string]$controls.txtTenantId.Text)); ConfiguredAppId = $(Format-MegLiteral ([string]$controls.txtAppId.Text)); StartedUtc = `$megPhaseStart.ToString('o'); EndedUtc = `$megEnd.ToString('o'); DurationSeconds = [math]::Round((`$megEnd - `$megPhaseStart).TotalSeconds,3); Runtime = `$PSVersionTable.PSVersion.ToString(); Modules = @(Get-Module | ForEach-Object { [pscustomobject]@{ Name = `$_.Name; Version = `$_.Version.ToString() } }); PlannedCommandCount = $plannedCount; NotAttemptedCount = [math]::Max(0, $plannedCount - `$script:megCommandResults.Count); Commands = @(`$script:megCommandResults); Failures = @(`$script:m365Failures | ForEach-Object { Protect-MegReportText `$_ }); Output = `$megOutput; StagingRemains = (Test-Path -LiteralPath `$stagingDir); Status = if (`$script:m365Failures.Count -or -not `$megOutput.EnumerationComplete -or `$script:megCommandResults.Count -lt $plannedCount) { 'IncompleteOrErrors' } else { 'NoReportedErrors' }; Completeness = 'Not independently verified'; Integrity = 'Not assessed' }")
    [void]$sb.AppendLine("        Write-MegCollectionReport -Path `$finalDir -Report `$megReport")
    [void]$sb.AppendLine("    } catch {")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Collection report generation failed'")
    [void]$sb.AppendLine("        Write-Warning 'Collection report could not be fully written; existing files were not overwritten.'")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    Write-Host `"$Phase output destination: `$finalDir`"")
    [void]$sb.AppendLine("    if (`$script:m365Failures.Count -gt 0) {")
    [void]$sb.AppendLine("        Write-Host ''")
    [void]$sb.AppendLine("        Write-Host `"[SUMMARY] `$(`$script:m365Failures.Count) failure(s) recorded in $Phase phase:`" -ForegroundColor Yellow")
    [void]$sb.AppendLine("        `$script:m365Failures | ForEach-Object { Write-Host ('  - ' + (Protect-MegReportText `$_)) -ForegroundColor Yellow }")
    [void]$sb.AppendLine("        throw 'Collection phase incomplete; review errors and retained staging files.'")
    [void]$sb.AppendLine("    } else {")
    [void]$sb.AppendLine("        Write-Host `"[SUMMARY] All $Phase cmdlets completed without reported errors; validate collection completeness separately.`" -ForegroundColor Green")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("}")
    $sb.ToString()
}

# ----------------------------------------
# Module management helpers (M.E.G Setup tab)
# Pure PowerShellGet logic - no $controls/WPF. Injected into the setup worker
# runspace by name; keep param() inside the body (rehydration/tests rely on it).
# ----------------------------------------
function Get-GraphSubmoduleName {
    param([Parameter(Mandatory)][ValidateSet('Graph','Beta')][string]$Family)

    $all = @(Get-InstalledModule -Name 'Microsoft.Graph.*' -ErrorAction SilentlyContinue)
    $names = switch ($Family) {
        'Graph' { $all | Where-Object { $_.Name -notlike 'Microsoft.Graph.Beta*' } }
        'Beta'  { $all | Where-Object { $_.Name -like 'Microsoft.Graph.Beta.*' } }
    }
    # Authentication last: every other submodule depends on it, so it must be
    # uninstalled after them
    ,@($names | Select-Object -ExpandProperty Name -Unique | Sort-Object |
        Sort-Object { if ($_ -eq 'Microsoft.Graph.Authentication') { 1 } else { 0 } })
}

function Get-ModuleUpdateStatus {
    param([Parameter(Mandatory)][string]$Name)

    # PowerShellGet Version values can be strings with prerelease suffixes;
    # strip the suffix and cast defensively
    $toVersion = {
        param($v)
        $base = ("$v" -split '-')[0]
        $out = $null
        if ([version]::TryParse($base, [ref]$out)) { $out } else { $null }
    }

    $installed = @(Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue |
        Sort-Object { & $toVersion $_.Version } -Descending)
    $highest = if ($installed.Count -gt 0) { $installed[0] } else { $null }

    $scope = $null
    if ($installed.Count -gt 0) {
        $scopes = @($installed | ForEach-Object {
            if ("$($_.InstalledLocation)" -like "$env:ProgramFiles*") { 'AllUsers' } else { 'CurrentUser' }
        } | Select-Object -Unique)
        if ($scopes.Count -gt 1) { $scope = 'Mixed' } else { $scope = $scopes[0] }
    }

    $found = $null
    try { $found = Find-Module -Name $Name -Repository PSGallery -ErrorAction Stop }
    catch { $found = $null }

    $latestV  = if ($found)   { & $toVersion $found.Version }   else { $null }
    $highestV = if ($highest) { & $toVersion $highest.Version } else { $null }

    $status =
        if ($installed.Count -eq 0) { 'NotInstalled' }
        elseif (-not $found)        { 'GalleryUnreachable' }
        elseif ($latestV -and $highestV) {
            if ($latestV -gt $highestV) { 'UpdateAvailable' } else { 'Current' }
        }
        else {
            # Unparseable version on either side: fall back to string equality
            if ("$($found.Version)" -eq "$($highest.Version)") { 'Current' } else { 'UpdateAvailable' }
        }

    @{
        Name              = $Name
        InstalledVersions = @($installed | ForEach-Object { "$($_.Version)" })
        HighestInstalled  = if ($highest) { "$($highest.Version)" } else { $null }
        Scope             = $scope
        Latest            = if ($found) { "$($found.Version)" } else { $null }
        Status            = $status
        StaleCount        = [Math]::Max(0, $installed.Count - 1)
    }
}

function Remove-OldModuleVersion {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$KeepVersion,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $removed = 0
    $warned  = 0
    $all = @()
    try { $all = @(Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue) }
    catch {
        [void]$Log.AppendLine("[WARN] $Name : could not enumerate installed versions - $($_.Exception.Message)")
        $warned++
    }
    foreach ($m in $all) {
        if ("$($m.Version)" -eq $KeepVersion) { continue }
        if (-not $PSCmdlet.ShouldProcess("$Name $($m.Version)", "Remove superseded module version")) { continue }
        try {
            Uninstall-Module -Name $Name -RequiredVersion "$($m.Version)" -Force -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $Name $($m.Version) removed (superseded by $KeepVersion).")
            $removed++
        }
        catch {
            [void]$Log.AppendLine("[WARN] $Name $($m.Version) could not be removed - $($_.Exception.Message) If this is the Program Files copy, remove it from an elevated session.")
            $warned++
        }
    }
    @{ Removed = $removed; Warned = $warned }
}

function Invoke-ModuleUpdate {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $status = Get-ModuleUpdateStatus -Name $Name

    switch ($status.Status) {
        'NotInstalled' {
            [void]$Log.AppendLine("[SKIP] $Name not installed - use Install Selected first.")
            return
        }
        'GalleryUnreachable' {
            [void]$Log.AppendLine("[WARN] $Name : could not query PSGallery for the latest version.")
            return
        }
        'UpdateAvailable' {
            [void]$Log.AppendLine("[RUN]  Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber  ($($status.HighestInstalled) -> $($status.Latest))")
            Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $Name updated $($status.HighestInstalled) -> $($status.Latest).")
            if ($status.Scope -in @('AllUsers','Mixed')) {
                [void]$Log.AppendLine("[WARN] $Name $($status.HighestInstalled) also exists in Program Files (AllUsers); the new CurrentUser $($status.Latest) takes precedence. Remove the old copy from an elevated session.")
            }
            [void](Remove-OldModuleVersion -Name $Name -KeepVersion $status.Latest -Log $Log)
        }
        'Current' {
            [void]$Log.AppendLine("[SKIP] $Name already current at $($status.HighestInstalled).")
            if ($status.StaleCount -gt 0) {
                [void]$Log.AppendLine("[RUN]  Removing $($status.StaleCount) stale version(s) of $Name.")
                [void](Remove-OldModuleVersion -Name $Name -KeepVersion $status.HighestInstalled -Log $Log)
            }
        }
    }

    # Graph meta-modules: also sweep stale versions of every installed submodule
    $family = $null
    if ($Name -eq 'Microsoft.Graph') { $family = 'Graph' }
    elseif ($Name -eq 'Microsoft.Graph.Beta') { $family = 'Beta' }
    if ($family) {
        foreach ($sub in (Get-GraphSubmoduleName -Family $family)) {
            $subAll = @(Get-InstalledModule -Name $sub -AllVersions -ErrorAction SilentlyContinue |
                Sort-Object { [version](("$($_.Version)" -split '-')[0]) } -Descending)
            if ($subAll.Count -gt 1) {
                [void](Remove-OldModuleVersion -Name $sub -KeepVersion "$($subAll[0].Version)" -Log $Log)
            }
        }
    }
}

function Invoke-ModuleUninstall {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $family = $null
    if ($Name -eq 'Microsoft.Graph') { $family = 'Graph' }
    elseif ($Name -eq 'Microsoft.Graph.Beta') { $family = 'Beta' }

    # Meta-modules first (submodules are their dependencies), Authentication
    # last (everything depends on it) - Get-GraphSubmoduleName orders it last
    $targets = @($Name)
    if ($family) {
        $subs = Get-GraphSubmoduleName -Family $family
        if ($family -eq 'Graph') {
            $betaRemains = @(Get-InstalledModule -Name 'Microsoft.Graph.Beta*' -ErrorAction SilentlyContinue).Count -gt 0
            if ($betaRemains -and ($subs -contains 'Microsoft.Graph.Authentication')) {
                $subs = @($subs | Where-Object { $_ -ne 'Microsoft.Graph.Authentication' })
                [void]$Log.AppendLine("[INFO] Keeping Microsoft.Graph.Authentication - installed Microsoft.Graph.Beta modules depend on it.")
            }
        }
        elseif ($family -eq 'Beta') {
            # If no non-Beta Graph module remains, Authentication would be orphaned
            $graphRemains = @(Get-InstalledModule -Name 'Microsoft.Graph' -ErrorAction SilentlyContinue).Count -gt 0 -or
                            @(Get-GraphSubmoduleName -Family 'Graph' | Where-Object { $_ -ne 'Microsoft.Graph.Authentication' }).Count -gt 0
            if (-not $graphRemains -and @(Get-InstalledModule -Name 'Microsoft.Graph.Authentication' -ErrorAction SilentlyContinue).Count -gt 0) {
                $subs = @($subs) + @('Microsoft.Graph.Authentication')
            }
        }
        [void]$Log.AppendLine("[INFO] $Name is a meta-module - also removing $(@($subs).Count) submodule(s).")
        $targets = @($targets) + @($subs)
    }

    foreach ($t in $targets) {
        if (-not (Get-InstalledModule -Name $t -ErrorAction SilentlyContinue)) {
            [void]$Log.AppendLine("[SKIP] $t not installed.")
            continue
        }
        if (-not $PSCmdlet.ShouldProcess($t, "Uninstall all module versions")) { continue }
        try {
            Uninstall-Module -Name $t -AllVersions -Force -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $t uninstalled.")
        }
        catch {
            # One stuck version must not keep the rest installed - retry per version
            $failedCount = 0
            foreach ($v in @(Get-InstalledModule -Name $t -AllVersions -ErrorAction SilentlyContinue)) {
                try { Uninstall-Module -Name $t -RequiredVersion "$($v.Version)" -Force -ErrorAction Stop }
                catch {
                    $failedCount++
                    [void]$Log.AppendLine("[WARN] $t $($v.Version) could not be removed - $($_.Exception.Message) If this is the Program Files copy, remove it from an elevated session.")
                }
            }
            if ($failedCount -eq 0) { [void]$Log.AppendLine("[OK]   $t uninstalled (per-version).") }
        }
    }
}

function ConvertTo-MegModuleStatusRow {
    param([hashtable]$Status)
    [pscustomobject]@{
        Name = [string]$Status.Name
        Installed = if ($Status.HighestInstalled) { [string]$Status.HighestInstalled } else { 'Not detected' }
        Scope = if ($Status.Scope) { [string]$Status.Scope } else { '-' }
        Latest = if ($Status.Latest) { [string]$Status.Latest } else { 'Unknown' }
        Status = switch ($Status.Status) {
            'Current' { 'Current' }
            'UpdateAvailable' { 'Update available' }
            'NotInstalled' { 'Not detected' }
            'GalleryUnreachable' { 'Gallery unreachable' }
            default { 'Unverified' }
        }
    }
}

function Invoke-SetupAction {
    param([ValidateSet('Install','Update','Uninstall','Check')][string]$Action)

    $selected = @()
    if ($Action -eq 'Check') {
        # Check is read-only and surveys everything, regardless of checkboxes
        foreach ($v in $setupItems.Values) { $selected += $v }
    }
    else {
        foreach ($key in $setupItems.Keys) {
            if ($controls[$key] -and $controls[$key].IsChecked) {
                $selected += $setupItems[$key]
            }
        }
        if ($selected.Count -eq 0) {
            $controls.txtErrors.Text = 'Nothing selected — tick one or more items in the M.E.G Setup tab.'
            return
        }
    }
    $controls.txtErrors.Text = ''

    if ($Action -ne 'Check') {
        $confirmText = "Run $Action for $($selected.Count) item(s) in this session (CurrentUser scope)?"
        if ($Action -eq 'Update') {
            $confirmText += " Older side-by-side versions are removed after a successful update."
        }
        if ($Action -eq 'Uninstall' -and @($selected | Where-Object { $_.Name -in 'Microsoft.Graph','Microsoft.Graph.Beta' }).Count -gt 0) {
            $confirmText += " Graph meta-modules are removed together with their Microsoft.Graph.* submodules."
        }
        $confirm = [System.Windows.MessageBox]::Show(
            $confirmText,
            "M.E.G Setup - $Action",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Question)
        if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }
    }

    # Flatten selection to plain data for the worker runspace
    $items = @(foreach ($i in $selected) { @{ Name = [string]$i.Name; Type = [string]$i.Type } })

    # The worker runspace does not inherit script functions - ship definitions
    $helpers = @{}
    foreach ($h in @('Get-GraphSubmoduleName','Get-ModuleUpdateStatus','Remove-OldModuleVersion','Invoke-ModuleUpdate','Invoke-ModuleUninstall','ConvertTo-MegModuleStatusRow')) {
        $helpers[$h] = (Get-Command $h -CommandType Function).Definition
    }

    $controls.gridSetupStatus.ItemsSource = $null
    $controls.txtSetupCommands.Text = "# M.E.G Setup - $Action starting..."
    Set-Status "M.E.G Setup: $Action running..."

    Start-AsyncTask `
        -TaskArgs @{ Action = $Action; Items = $items; Helpers = $helpers } `
        -DisableButtons @('btnSetupCheck','btnSetupInstall','btnSetupUpdate','btnSetupUninstall') `
        -Work {
            param($Sync, $TaskArgs)

            $Action = $TaskArgs.Action
            foreach ($kv in $TaskArgs.Helpers.GetEnumerator()) {
                Set-Item -Path "function:$($kv.Key)" -Value ([scriptblock]::Create($kv.Value))
            }
            $log = New-Object System.Text.StringBuilder
            [void]$log.AppendLine("# M.E.G Setup - $Action (CurrentUser scope)")
            [void]$log.AppendLine('')
            if ($Action -eq 'Check') {
                [void]$log.AppendLine("[INFO] GUI PowerShell: $($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)")
                $userModDir = if ($PSVersionTable.PSEdition -eq 'Core') { 'PowerShell\Modules' } else { 'WindowsPowerShell\Modules' }
                [void]$log.AppendLine("[INFO] CurrentUser installs target: $(Join-Path ([Environment]::GetFolderPath('MyDocuments')) $userModDir)")
                if ($PSVersionTable.PSEdition -eq 'Core') {
                    [void]$log.AppendLine("[WARN] M.E.G is running under PowerShell 7 - Setup installs land in Documents\PowerShell\Modules, which the Windows PowerShell 5.1 EXO window cannot see.")
                }
                [void]$log.AppendLine('')
            }
            $Sync.Log = $log.ToString()

            $hasPsItem = $TaskArgs.Items | Where-Object { $_.Type -eq 'Module' -or $_.Type -eq 'Script' }
            if ($hasPsItem -and $Action -ne 'Check') {
                try {
                    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop
                    [void]$log.AppendLine('[INFO] Process execution policy set to Bypass.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] Could not set execution policy: $($_.Exception.Message)")
                }
            }
            if ($hasPsItem) {
                try {
                    Import-Module PackageManagement -ErrorAction Stop
                    Import-Module PowerShellGet     -ErrorAction Stop
                    [void]$log.AppendLine('[INFO] PackageManagement and PowerShellGet imported.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] Could not import PowerShellGet: $($_.Exception.Message)")
                }
            }
            if ($Action -eq 'Install' -and $hasPsItem) {
                try {
                    if (-not (Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue)) {
                        Register-PSRepository -Default
                    }
                    Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction SilentlyContinue
                    [void]$log.AppendLine('[INFO] PSGallery registered and trusted.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] PSGallery setup: $($_.Exception.Message)")
                }
            }
            $Sync.Log = $log.ToString()

            $statusRows = @()
            foreach ($item in $TaskArgs.Items) {
                $name = $item.Name
                $Sync.Status = "M.E.G Setup: $Action $name..."
                try {
                    switch ($item.Type) {
                        'Module' {
                            switch ($Action) {
                                'Install' {
                                    [void]$log.AppendLine("[RUN]  Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber")
                                    $Sync.Log = $log.ToString()
                                    Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name installed.")
                                    # Repeated installs must not accumulate versions
                                    $postStatus = Get-ModuleUpdateStatus -Name $name
                                    if ($postStatus.HighestInstalled) {
                                        [void](Remove-OldModuleVersion -Name $name -KeepVersion $postStatus.HighestInstalled -Log $log)
                                    }
                                }
                                'Update'    { Invoke-ModuleUpdate -Name $name -Log $log }
                                'Uninstall' { Invoke-ModuleUninstall -Name $name -Log $log }
                                'Check' {
                                    $s = Get-ModuleUpdateStatus -Name $name
                                    $statusRows += ConvertTo-MegModuleStatusRow -Status $s
                                    $installedDesc = 'not installed'
                                    if ($s.Status -ne 'NotInstalled') {
                                        $installedDesc = "installed $($s.HighestInstalled) ($($s.Scope))"
                                        if ($s.StaleCount -gt 0) { $installedDesc += " +$($s.StaleCount) stale" }
                                    }
                                    $latestDesc = 'latest ?'
                                    if ($s.Latest) { $latestDesc = "latest $($s.Latest)" }
                                    $verdict = switch ($s.Status) {
                                        'Current'            { 'current' }
                                        'UpdateAvailable'    { "UPDATE AVAILABLE $($s.HighestInstalled) -> $($s.Latest)" }
                                        'NotInstalled'       { '-' }
                                        'GalleryUnreachable' { 'gallery unreachable' }
                                    }
                                    [void]$log.AppendLine(("{0,-28} {1,-38} {2,-16} {3}" -f $name, $installedDesc, $latestDesc, $verdict))
                                    if ($name -in 'Microsoft.Graph','Microsoft.Graph.Beta') {
                                        $fam = 'Graph'
                                        if ($name -eq 'Microsoft.Graph.Beta') { $fam = 'Beta' }
                                        $subs = Get-GraphSubmoduleName -Family $fam
                                        if ($subs.Count -gt 0) {
                                            $staleSubs = 0
                                            foreach ($sub in $subs) {
                                                $staleSubs += [Math]::Max(0, @(Get-InstalledModule -Name $sub -AllVersions -ErrorAction SilentlyContinue).Count - 1)
                                            }
                                            [void]$log.AppendLine(("{0,-28} {1} submodule(s) installed, {2} stale submodule version(s)" -f '', $subs.Count, $staleSubs))
                                        }
                                    }
                                }
                            }
                        }
                        'Script' {
                            switch ($Action) {
                                'Install' {
                                    [void]$log.AppendLine("[RUN]  Install-Script -Name $name -Scope CurrentUser -Force")
                                    $Sync.Log = $log.ToString()
                                    Install-Script -Name $name -Scope CurrentUser -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script installed.")
                                }
                                'Update' {
                                    [void]$log.AppendLine("[RUN]  Install-Script -Name $name -Scope CurrentUser -Force")
                                    $Sync.Log = $log.ToString()
                                    Install-Script -Name $name -Scope CurrentUser -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script updated.")
                                }
                                'Uninstall' {
                                    [void]$log.AppendLine("[RUN]  Uninstall-Script -Name $name -Force")
                                    $Sync.Log = $log.ToString()
                                    Uninstall-Script -Name $name -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script uninstalled.")
                                }
                            }
                        }
                        'Git' {
                            $wingetArgs = switch ($Action) {
                                'Install'   { @('install', $name, '--silent', '--accept-package-agreements', '--accept-source-agreements') }
                                'Update'    { @('upgrade', $name, '--silent', '--accept-package-agreements', '--accept-source-agreements') }
                                'Uninstall' { @('uninstall', $name, '--silent') }
                            }
                            [void]$log.AppendLine("[RUN]  winget $($wingetArgs -join ' ')")
                            $Sync.Log = $log.ToString()
                            $wingetOut = & winget @wingetArgs 2>&1 | Out-String
                            if ($wingetOut.Trim()) { [void]$log.AppendLine($wingetOut.TrimEnd()) }
                            if ($LASTEXITCODE -ne 0) { throw "winget exited with code $LASTEXITCODE" }
                            [void]$log.AppendLine("[OK]   $name ($Action via winget) complete.")
                        }
                    }
                }
                catch {
                    [void]$log.AppendLine("[FAIL] $name : $($_.Exception.Message)")
                    if ($Action -eq 'Check' -and -not @($statusRows | Where-Object { $_.Name -eq $name }).Count) {
                        $statusRows += [pscustomobject]@{ Name = $name; Installed = 'Unknown'; Scope = 'Unknown'; Latest = 'Unknown'; Status = 'Check failed' }
                    }
                }
                $Sync.Log = $log.ToString()
            }

            [void]$log.AppendLine('')
            [void]$log.AppendLine('# Done.')
            $Sync.Log = $log.ToString()
            $Sync.Result = @{ Action = $Action; Rows = @($statusRows) }
            $Sync.Done = $true
        } `
        -OnProgress {
            param($Sync)
            if ($Sync.Status) { Set-Status $Sync.Status }
            if ($Sync.Log -and $controls.txtSetupCommands.Text -ne $Sync.Log) {
                $controls.txtSetupCommands.Text = $Sync.Log
                $controls.txtSetupCommands.ScrollToEnd()
            }
        } `
        -OnComplete {
            param($Sync)
            if ($Sync.Log) {
                $controls.txtSetupCommands.Text = $Sync.Log
                $controls.txtSetupCommands.ScrollToEnd()
            }
            if ($Sync.Error) {
                $controls.txtErrors.Text = "Setup task error: $($Sync.Error)"
                Set-Status ''
            }
            else {
                if ($Sync.Result -and $Sync.Result.Action -eq 'Check') { $controls.gridSetupStatus.ItemsSource = @($Sync.Result.Rows) }
                $actionLabel = if ($Sync.Result -and $Sync.Result.Action) { $Sync.Result.Action } else { 'action' }
                Set-Status "M.E.G Setup: $actionLabel complete."
            }
        }
}

# ----------------------------------------
# Background task plumbing (one task at a time)
# ----------------------------------------
# Pattern: the worker runspace writes plain values (strings/bools/hashtables of
# strings) into a synchronized hashtable; a DispatcherTimer on the UI thread
# polls it. Worker scriptblocks must only reference $Sync and $TaskArgs -
# $controls/$window/$script: variables do not exist in the worker runspace.
$script:AsyncJob   = $null
$script:AsyncTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:AsyncTimer.Interval = [TimeSpan]::FromMilliseconds(250)

function Start-AsyncTask {
    param(
        [Parameter(Mandatory)][scriptblock]$Work,   # param($Sync,$TaskArgs) - runs in background runspace
        [hashtable]$TaskArgs = @{},                 # plain data only
        [string[]]$DisableButtons = @(),
        [scriptblock]$OnProgress = $null,           # param($Sync) - UI thread, every tick
        [scriptblock]$OnComplete = $null            # param($Sync) - UI thread, once
    )

    if ($script:AsyncJob) {
        $controls.txtErrors.Text = 'Another background task is still running.'
        return
    }

    $sync = [hashtable]::Synchronized(@{
        Status = ''      # short transient text for the status bar
        Log    = ''      # full log text (setup actions)
        Done   = $false
        Result = $null   # plain hashtable describing the outcome
        Error  = $null   # terminal error message string
    })

    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.ThreadOptions  = 'ReuseThread'
    $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($Work).AddArgument($sync).AddArgument($TaskArgs)

    foreach ($name in $DisableButtons) {
        if ($controls[$name]) { $controls[$name].IsEnabled = $false }
    }

    $script:AsyncJob = @{
        PowerShell = $ps
        Runspace   = $rs
        Handle     = $ps.BeginInvoke()
        Sync       = $sync
        OnProgress = $OnProgress
        OnComplete = $OnComplete
        Buttons    = $DisableButtons
    }
    $script:AsyncTimer.Start()
}

$script:AsyncTimer.Add_Tick({
    $job = $script:AsyncJob
    if (-not $job) { $script:AsyncTimer.Stop(); return }
    $sync = $job.Sync

    if ($job.OnProgress) { & $job.OnProgress $sync }

    if ($sync.Done -or $job.Handle.IsCompleted) {
        $script:AsyncTimer.Stop()
        $script:AsyncJob = $null
        try { [void]$job.PowerShell.EndInvoke($job.Handle) }
        catch { if (-not $sync.Error) { $sync.Error = $_.Exception.Message } }
        $job.PowerShell.Dispose()
        $job.Runspace.Close()
        $job.Runspace.Dispose()

        foreach ($name in $job.Buttons) {
            if ($controls[$name]) { $controls[$name].IsEnabled = $true }
        }
        Update-TenantButtonState
        if ($job.OnComplete) { & $job.OnComplete $sync }
    }
})

# ----------------------------------------
# Event wiring
# ----------------------------------------
$controls.btnHealthCheck.Add_Click({
    if ($script:AsyncJob) { return }
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) { return }
    $config = $script:tenantConfigs[$idx]
    $output = [string]$controls.txtOutputDir.Text
    $cloud = [bool]$controls.cbHealthCloud.IsChecked
    $healthDefs = @{}
    foreach ($name in 'ConvertTo-MegHealthRow','Get-MegHealthSummary','Test-MegHealthIdentity','Get-MegCertificateHealth','Get-MegOutputHealth','Get-MegPermissionHealth') {
        $healthDefs[$name] = (Get-Command $name -CommandType Function).Definition
    }
    $permissionData = $null
    try { $permissionData = Get-MegHealthReadbackDefinition -InstallerText $installerScriptText }
    catch { Write-Verbose 'Permission read-back definitions unavailable.' }
    $controls.gridHealthResults.ItemsSource = $null
    $controls.txtHealthSummary.Text = 'Checking selected tenant...'
    $argsHealth = @{
        Config = $config; Output = $output; Cloud = $cloud; Definitions = $healthDefs; PermissionData = $permissionData
        GraphSelected = [bool](@(Get-SelectedCommand -Map $graphCommands).Count)
        ExoSelected = [bool](@(Get-SelectedCommand -Map $exoCommands).Count -or $controls.cbUALTriage.IsChecked)
        UalGraph = [bool](-not $controls.cbUALTriage.IsChecked -and ($controls.cbUalAll.IsChecked -or $controls.dpUalStart.SelectedDate -or $controls.dpUalEnd.SelectedDate -or $controls.txtUalDaysBack.Text.Trim()))
    }
    # Prevent tenant selection and competing authentication/setup while the worker is active.
    Start-AsyncTask -TaskArgs $argsHealth -DisableButtons @('btnHealthCheck','cmbTenant','btnRefresh','btnTestUal','btnUninstall','btnInstall','btnBuild','btnExecute','btnSetupCheck','btnSetupInstall','btnSetupUpdate','btnSetupUninstall','txtOutputDir','cbHealthCloud') -Work {
        param($Sync,$TaskArgs)
        $ProgressPreference = 'SilentlyContinue'
        try {
            foreach ($entry in $TaskArgs.Definitions.GetEnumerator()) { Set-Item -LiteralPath ("Function:\" + $entry.Key) -Value ([scriptblock]::Create($entry.Value)) -ErrorAction Stop }
            $c = $TaskArgs.Config
            $rows = New-Object 'System.Collections.Generic.List[object]'
            $rows.Add((Test-MegHealthIdentity $c))
            foreach ($row in @(Get-MegCertificateHealth -Thumbprint ([string]$c.CertificateThumbprint))) { $rows.Add($row) }
            foreach ($row in @(Get-MegOutputHealth -Path $TaskArgs.Output)) { $rows.Add($row) }
            $Sync.Status = 'Checking modules and runtime...'
            foreach ($module in 'Microsoft.Graph.Authentication','ExchangeOnlineManagement','Microsoft-Extractor-Suite') {
                $needed = $module -eq 'Microsoft-Extractor-Suite' -or ($module -eq 'Microsoft.Graph.Authentication' -and ($TaskArgs.GraphSelected -or $TaskArgs.UalGraph -or $TaskArgs.Cloud)) -or ($module -eq 'ExchangeOnlineManagement' -and ($TaskArgs.ExoSelected -or $TaskArgs.Cloud))
                try {
                    $found = Get-Module -ListAvailable -Name $module -ErrorAction Stop | Sort-Object Version -Descending | Select-Object -First 1
                    if ($found) { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status 'PASS' -Detail ("Discovered version " + $found.Version + '; discovery only, not import or cmdlet availability.'))) }
                    else { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status $(if ($needed) {'FAIL'} else {'WARN'}) -Detail 'Not discovered in current module paths.')) }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status 'UNVERIFIED' -Detail 'Module discovery failed.')) }
            }
            $pwsh = Get-Command pwsh.exe -ErrorAction SilentlyContinue
            if ($TaskArgs.UalGraph -and -not $pwsh) { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'WARN' -Detail 'PowerShell 7 not found; Graph UAL queries may fail under Windows PowerShell 5.1.')) }
            elseif ($pwsh) { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'UNVERIFIED' -Detail 'PowerShell 7 executable discovered; its version and module compatibility were not independently checked.')) }
            else { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'PASS' -Detail 'Windows PowerShell available; no Graph UAL date selection detected.')) }

            $localOK = -not @($rows | Where-Object { $_.Check -in @('Tenant configuration','Local certificate','Private key','Certificate validity') -and $_.Status -in @('FAIL','UNVERIFIED') }).Count
            if (-not $TaskArgs.Cloud -or -not $localOK) {
                $reason = if (-not $TaskArgs.Cloud) { 'Cloud checks not requested.' } else { 'Local identity or certificate prerequisite not verified.' }
                foreach ($check in 'Graph authentication','Application permissions','Exchange authentication','Exchange audit configuration') { $rows.Add((ConvertTo-MegHealthRow -Check $check -Status 'UNVERIFIED' -Detail $reason)) }
            }
            else {
                $Sync.Status = 'Checking Microsoft Graph...'
                $graphAttempted = $false; $permissionRow = $null
                try {
                    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
                    $graphAttempted = $true
                    Connect-MgGraph -ClientId $c.AppId -TenantId $c.TenantId -CertificateThumbprint $c.CertificateThumbprint -ContextScope Process -NoWelcome -ErrorAction Stop | Out-Null
                    $ctx = Get-MgContext -ErrorAction Stop
                    if (-not $ctx -or $ctx.TenantId -ne $c.TenantId -or $ctx.ClientId -ne $c.AppId -or $ctx.AuthType -ne 'AppOnly') {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'FAIL' -Detail 'Authenticated context does not match the configured app-only identity.'))
                    }
                    else {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'PASS' -Detail 'App-only context matches configured tenant and application.'))
                        try {
                            if (-not $TaskArgs.PermissionData) { throw 'Verifier unavailable.' }
                            foreach ($entry in $TaskArgs.PermissionData.Definitions.GetEnumerator()) { Set-Item -LiteralPath ("Function:\" + $entry.Key) -Value ([scriptblock]::Create($entry.Value)) -ErrorAction Stop }
                            $endpoint = 'https://graph.microsoft.com'
                            $appId = ([guid]$c.AppId).ToString()
                            $read = { param($Uri) Invoke-MgGraphRequest -Method GET -Uri $Uri -ErrorAction Stop }
                            $apps = @(Get-MegGraphPage -Uri "$endpoint/v1.0/applications?%24filter=appId%20eq%20%27$appId%27" -Endpoint $endpoint -ReadRequest $read)
                            $principals = @(Get-MegGraphPage -Uri "$endpoint/v1.0/servicePrincipals?%24filter=appId%20eq%20%27$appId%27" -Endpoint $endpoint -ReadRequest $read)
                            if ($apps.Count -ne 1 -or $principals.Count -ne 1 -or $apps[0].appId -ne $appId -or $principals[0].appId -ne $appId) { throw 'Application lookup ambiguous.' }
                            $report = Test-MegPermissionReadback -TenantId $c.TenantId -ApplicationId $appId -ApplicationObjectId $apps[0].id -ServicePrincipalId $principals[0].id -Endpoint $endpoint -Resources $TaskArgs.PermissionData.Resources
                            $permissionRow = Get-MegPermissionHealth $report
                        }
                        catch { $permissionRow = ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Read-only application permission lookup failed or was denied.' }
                    }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'FAIL' -Detail 'Graph import or certificate authentication failed; no raw credential-bearing error displayed.')) }
                finally {
                    if ($graphAttempted) { try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Graph session cleanup' -Status 'WARN' -Detail 'Disconnect could not be confirmed.')) } }
                }
                if (-not $permissionRow) { $permissionRow = ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Graph identity was not verified.' }
                $rows.Add($permissionRow)
                $Sync.Status = 'Checking Exchange Online...'
                $exoAttempted = $false; $auditRow = $null
                try {
                    Import-Module ExchangeOnlineManagement -ErrorAction Stop
                    $connectArgs = @{ CertificateThumbprint = $c.CertificateThumbprint; AppId = $c.AppId; Organization = $c.PrimaryDomain; CommandName = @('Get-AdminAuditLogConfig'); ShowBanner = $false; ErrorAction = 'Stop' }
                    if ((Get-Command Connect-ExchangeOnline -ErrorAction Stop).Parameters.ContainsKey('DisableWAM')) { $connectArgs.DisableWAM = $true }
                    $exoAttempted = $true
                    Connect-ExchangeOnline @connectArgs | Out-Null
                    $connections = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object { $_.AppId -eq $c.AppId -and $_.TenantID -eq $c.TenantId -and $_.CertificateAuthentication -eq $true -and $_.State -eq 'Connected' })
                    if ($connections.Count -ne 1) {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'UNVERIFIED' -Detail 'Connection identity could not be uniquely confirmed; no audit query issued.'))
                    }
                    else {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'PASS' -Detail 'Connection metadata matches configured tenant and certificate application.'))
                        try {
                            $audit = Get-AdminAuditLogConfig -ErrorAction Stop
                            if ($null -eq $audit.UnifiedAuditLogIngestionEnabled) { throw 'Audit status unavailable.' }
                            $auditRow = if ($audit.UnifiedAuditLogIngestionEnabled -eq $true) { ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'PASS' -Detail 'Read-only query succeeded; UAL ingestion enabled.' } else { ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'WARN' -Detail 'Read-only query succeeded; UAL ingestion not enabled.' }
                        }
                        catch { $auditRow = ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'UNVERIFIED' -Detail 'Read-only audit configuration query failed or was denied.' }
                    }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'FAIL' -Detail 'Exchange import, connection or identity query failed.')) }
                finally {
                    if ($exoAttempted) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null } catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange session cleanup' -Status 'WARN' -Detail 'Disconnect could not be confirmed.')) } }
                }
                if (-not $auditRow) { $auditRow = ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'UNVERIFIED' -Detail 'Exchange identity was not verified.' }
                $rows.Add($auditRow)
            }
            $Sync.Result = @{ Rows = @($rows.ToArray()); Summary = Get-MegHealthSummary -Rows $rows.ToArray(); Tenant = [string]$c.PrimaryDomain; CheckedUtc = [datetime]::UtcNow.ToString('u') }
        }
        catch { $Sync.Error = 'Health check interrupted; no complete result is available.' }
        finally { $Sync.Done = $true }
    } -OnProgress {
        param($Sync)
        if ($Sync.Status) { Set-Status $Sync.Status }
    } -OnComplete {
        param($Sync)
        if ($Sync.Error -or -not $Sync.Result) { $controls.txtHealthSummary.Text = 'UNVERIFIED: health check did not complete.' }
        else {
            $controls.gridHealthResults.ItemsSource = @($Sync.Result.Rows)
            $sum = $Sync.Result.Summary
            $controls.txtHealthSummary.Text = '{0} | {1} | {2} | PASS {3}, WARN {4}, FAIL {5}, UNVERIFIED {6}' -f $sum.Overall,$Sync.Result.Tenant,$Sync.Result.CheckedUtc,$sum.Pass,$sum.Warn,$sum.Fail,$sum.Unverified
        }
        Set-Status ''
    }
})

$controls.btnRefresh.Add_Click({ Update-TenantList })
$controls.cmbTenant.Add_SelectionChanged({ Set-TenantField })
$controls.txtOutputDir.Add_TextChanged({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current output path.' })
$controls.cbHealthCloud.Add_Checked({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current options.' })
$controls.cbHealthCloud.Add_Unchecked({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current options.' })

$controls.btnSelectAll.Add_Click({
    $excludeFromSelectAll = @(
        'cbShowMailboxRules',
        'cbMailboxAuditLog',
        'cbUALClassic',
        'cbEmail','cbAttachment','cbShowEmail',
        'cbSessions','cbMessageIDs',
        'cbShowTransportRules',
        'cbMessageTrace'
    )
    foreach ($key in @($exoCommands.Keys) + @($graphCommands.Keys)) {
        if ($excludeFromSelectAll -contains $key) { continue }
        if ($controls[$key]) { $controls[$key].IsChecked = $true }
    }
})

$controls.btnSelectNone.Add_Click({
    foreach ($key in @($exoCommands.Keys) + @($graphCommands.Keys)) {
        if ($controls[$key]) { $controls[$key].IsChecked = $false }
    }
})

$controls.btnBuild.Add_Click({
    $built = Get-CommandText
    if ($null -ne $built) {
        $script:lastBuildResult = $built
        $controls.txtCommands.Text = $built.Preview
    }
})

$controls.btnExecute.Add_Click({
    if (-not $script:lastBuildResult -or
        (-not $script:lastBuildResult.Graph -and -not $script:lastBuildResult.Exo)) {
        $controls.txtErrors.Text = 'Nothing to execute - click Build Commands first.'
        return
    }

    if ($script:lastBuildResult.TenantId -ne $controls.txtTenantId.Text -or $script:lastBuildResult.AppId -ne $controls.txtAppId.Text -or $script:lastBuildResult.OutputRoot -ne $controls.txtOutputDir.Text -or $script:lastBuildResult.CertificateThumbprint -ne $controls.txtThumbprint.Text -or $script:lastBuildResult.PrimaryDomain -ne $controls.txtDomain.Text) {
        $controls.txtErrors.Text = 'Tenant or output changed. Build Commands again before executing.'
        return
    }

    $windowCount = 0
    if ($script:lastBuildResult.Graph) { $windowCount++ }
    if ($script:lastBuildResult.Exo)   { $windowCount++ }

    $prompt = if ($windowCount -eq 2) {
        'Run Graph and Exchange Online in two separate PowerShell windows in parallel?'
    } else {
        'Run the generated commands in a new PowerShell window?'
    }
    $result = [System.Windows.MessageBox]::Show($prompt, 'Execute',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Question)
    if ($result -ne [System.Windows.MessageBoxResult]::Yes) { return }

    $runStamp = (Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N')

    try {
    if ($script:lastBuildResult.Graph) {
        # Get-UALGraph 400s under Windows PowerShell 5.1: ConvertTo-Json serializes the
        # query dates as "\/Date(ms)\/" which the Graph API rejects. PS7 emits ISO 8601,
        # so prefer pwsh for the Graph window when it is installed.
        $graphPsExe = if (Get-Command pwsh.exe -ErrorAction SilentlyContinue) { 'pwsh.exe' } else { 'powershell.exe' }
        if ($graphPsExe -eq 'powershell.exe' -and $script:lastBuildResult.Graph -match 'Get-UALGraph') {
            $controls.txtWarnings.Text = 'PowerShell 7 (pwsh) not found - Get-UALGraph is known to fail with BadRequest under Windows PowerShell 5.1. Install PowerShell 7 to run UAL Graph searches.'
        }
        $tempGraph = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                     "M365_GUI_Graph_$([guid]::NewGuid().ToString('N')).ps1")
        Set-Content -LiteralPath $tempGraph -Value (Format-StagedCommand -Body $script:lastBuildResult.Graph -Phase 'Graph' -RunStamp $runStamp -CaseReference $controls.txtReportCase.Text -Examiner $controls.txtReportExaminer.Text) -Encoding UTF8 -ErrorAction Stop
        Start-Process $graphPsExe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempGraph)) -ErrorAction Stop
    }
    if ($script:lastBuildResult.Exo) {
        $tempExo = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                   "M365_GUI_EXO_$([guid]::NewGuid().ToString('N')).ps1")
        Set-Content -LiteralPath $tempExo -Value (Format-StagedCommand -Body $script:lastBuildResult.Exo -Phase 'Exo' -RunStamp $runStamp -CaseReference $controls.txtReportCase.Text -Examiner $controls.txtReportExaminer.Text) -Encoding UTF8 -ErrorAction Stop
        Start-Process powershell.exe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempExo)) -ErrorAction Stop
    }
    } catch {
        $controls.txtErrors.Text = "Collection launch failed (a prior phase may already be running): $($_.Exception.Message)"
    }
})

$controls.btnInstall.Add_Click({
    try {
        $tempScript = Join-Path $env:TEMP ("M365_App_Install_{0}.ps1" -f ([guid]::NewGuid().ToString('N')))
        Set-Content -LiteralPath $tempScript -Value $installerScriptText -Encoding UTF8 -ErrorAction Stop

        $argList = @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempScript),
                     '-ConfigRoot',('"{0}"' -f $ConfigRoot.TrimEnd('\')))
        if ($NewCert) { $argList += '-NewCert' }

        Start-Process powershell.exe -ArgumentList $argList -ErrorAction Stop
        $controls.txtErrors.Text = ''
        Set-Status 'Installer launched in a new PowerShell window. Click Refresh when it finishes.'
    }
    catch {
        $controls.txtErrors.Text = "Failed to launch installer window: $($_.Exception.Message)"
    }
})

$controls.btnUninstall.Add_Click({
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtErrors.Text = 'Pick a tenant first.'
        return
    }
    $t = $script:tenantConfigs[$idx]
    if (-not $t.AppId -or -not $t.TenantId -or -not $t.CertificateThumbprint) {
        $controls.txtErrors.Text = 'Selected tenant is missing AppId / TenantId / CertificateThumbprint in its config.'
        return
    }
    $parsedApp = [guid]::Empty
    $parsedTenant = [guid]::Empty
    if (-not [guid]::TryParse($t.AppId, [ref]$parsedApp) -or -not [guid]::TryParse($t.TenantId, [ref]$parsedTenant) -or $t.CertificateThumbprint -notmatch '\A[0-9A-Fa-f]{40}\z') {
        $controls.txtErrors.Text = 'Selected tenant has invalid application ID, tenant ID or certificate thumbprint.'
        return
    }
    $tenantFolder = Join-Path $ConfigRoot $t.FolderName
    $domainLabel  = if ($t.PrimaryDomain) { $t.PrimaryDomain } else { $t.FolderName }

    $confirm = [System.Windows.MessageBox]::Show(
        ("Uninstall the M365 App from tenant '{0}'?`r`n`r`nThis deletes the Azure AD application (AppId {1}).`r`nAll local configuration and evidence in '{2}' will be retained.`r`nCloud deletion cannot be undone." -f $domainLabel, $t.AppId, $tenantFolder),
        'Confirm Uninstall',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Warning)
    if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }

    $appIdLit        = $parsedApp.ToString()
    $tenantIdLit     = $parsedTenant.ToString()
    $thumbLit        = $t.CertificateThumbprint.Replace("'", "''")
    $domainLit       = Format-MegLiteral "Uninstall M365 App - tenant $domainLabel"

    $uninstallScript = @"
`$ErrorActionPreference = 'Continue'
Write-Host '============================================================'
Write-Host $domainLit
Write-Host '============================================================'

try {
    Get-Module Microsoft.Graph* | Remove-Module -Force -ErrorAction SilentlyContinue
    Import-Module Microsoft.Graph.Authentication -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Applications  -Force -ErrorAction Stop
}
catch {
    Write-Host "[ERROR] Failed to import Microsoft.Graph modules: `$(`$_.Exception.Message)" -ForegroundColor Red
    Read-Host 'Press Enter to close'
    return
}

Write-Host 'Connecting to Microsoft Graph (cert auth, app-only)...'
try {
    Connect-MgGraph -ClientId '$appIdLit' -TenantId '$tenantIdLit' -CertificateThumbprint '$thumbLit' -NoWelcome -ErrorAction Stop
    `$context = Get-MgContext -ErrorAction Stop
    if (-not `$context -or `$context.TenantId -ne '$tenantIdLit' -or `$context.ClientId -ne '$appIdLit') { throw 'Authenticated tenant or application mismatch; uninstall aborted.' }
    Write-Host '  [OK] Connected as the application (no user sign-in).' -ForegroundColor Green
}
catch {
    Write-Host "[ERROR] Connect-MgGraph (cert) failed: `$(`$_.Exception.Message)" -ForegroundColor Red
    Write-Host '  Cert auth requires Application.ReadWrite.All consent on the app.' -ForegroundColor Yellow
    Read-Host 'Press Enter to close'
    return
}

Write-Host "Looking up application by AppId $appIdLit..."
try {
    `$appResp = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/applications?`$filter=appId eq ''$appIdLit''' -ErrorAction Stop
    `$targetApps = @(`$appResp.value | Where-Object { `$_.appId -eq '$appIdLit' })
    if (`$targetApps.Count -eq 0) {
        Write-Host '[WARN] No application found with that AppId.' -ForegroundColor Yellow
    }
    elseif (`$targetApps.Count -gt 1) {
        Write-Host "[ABORT] Filter returned `$(`$targetApps.Count) applications for one AppId - refusing to delete (safety guard)." -ForegroundColor Red
    }
    else {
        `$app = `$targetApps[0]
        if (`$app.appId -ne '$appIdLit') {
            Write-Host "[ABORT] App `$(`$app.id) appId mismatch (`$(`$app.appId)) - refusing to delete." -ForegroundColor Red
        }
        else {
            Write-Host "Deleting application object `$(`$app.id)..."
            try {
                Invoke-MgGraphRequest -Method DELETE -Uri "https://graph.microsoft.com/v1.0/applications/`$(`$app.id)" -ErrorAction Stop
                Write-Host "  [OK] Application deleted." -ForegroundColor Green
            }
            catch {
                Write-Host "[ERROR] Application delete failed: `$(`$_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}
catch {
    Write-Host "[ERROR] Application lookup failed: `$(`$_.Exception.Message)" -ForegroundColor Red
}

try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Warning "Graph disconnect failed: `$(`$_.Exception.Message)" }

Write-Host ''
Write-Host 'Local configuration and evidence retained. Review the cloud operation result above.'
Read-Host 'Press Enter to close'
"@

    try {
        $tempScript = Join-Path $env:TEMP ("M365_App_Uninstall_{0}.ps1" -f ([guid]::NewGuid().ToString('N')))
        Set-Content -LiteralPath $tempScript -Value $uninstallScript -Encoding UTF8 -ErrorAction Stop
        Start-Process powershell.exe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempScript)) -ErrorAction Stop
        $controls.txtErrors.Text = ''
        Set-Status "Uninstall launched for '$domainLabel'. Click Refresh when it finishes."
    }
    catch {
        $controls.txtErrors.Text = "Failed to launch uninstall window: $($_.Exception.Message)"
    }
})

$controls.btnSetupSelectAll.Add_Click({
    foreach ($key in $setupItems.Keys) {
        if ($controls[$key]) { $controls[$key].IsChecked = $true }
    }
})

$controls.btnSetupSelectNone.Add_Click({
    foreach ($key in $setupItems.Keys) {
        if ($controls[$key]) { $controls[$key].IsChecked = $false }
    }
})

$controls.btnSetupCheck.Add_Click({ Invoke-SetupAction -Action 'Check' })
$controls.btnSetupInstall.Add_Click({ Invoke-SetupAction -Action 'Install' })
$controls.btnSetupUpdate.Add_Click({ Invoke-SetupAction -Action 'Update' })
$controls.btnSetupUninstall.Add_Click({ Invoke-SetupAction -Action 'Uninstall' })


$controls.btnTestUal.Add_Click({
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtErrors.Text = 'Pick a tenant first.'
        return
    }
    $t = $script:tenantConfigs[$idx]
    if (-not $t.AppId -or -not $t.CertificateThumbprint -or -not $t.PrimaryDomain) {
        $controls.txtErrors.Text = 'Selected tenant is missing AppId / Thumbprint / PrimaryDomain in its config.'
        return
    }

    $controls.txtErrors.Text = ''
    Set-Status "Connecting to Exchange Online for $($t.PrimaryDomain)..."

    Start-AsyncTask `
        -TaskArgs @{
            AppId      = [string]$t.AppId
            Thumbprint = [string]$t.CertificateThumbprint
            Domain     = [string]$t.PrimaryDomain
        } `
        -DisableButtons @('btnTestUal', 'btnUninstall', 'btnRefresh') `
        -Work {
            param($Sync, $TaskArgs)

            # EXO v3 lazy-loads cmdlets on first use; that step writes a progress bar
            # that can block a background runspace. Silence progress so the first
            # cmdlet call (Get-AdminAuditLogConfig) cannot hang on it.
            $ProgressPreference = 'SilentlyContinue'

            try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { $Sync.Log += "Execution policy change failed: $($_.Exception.Message)`r`n" }

            try {
                $Sync.Status = 'Importing ExchangeOnlineManagement...'
                Import-Module ExchangeOnlineManagement -ErrorAction Stop
            }
            catch {
                $Sync.Error = "ExchangeOnlineManagement module not available: $($_.Exception.Message)"
                $Sync.Done = $true
                return
            }

            $connected = $false
            try {
                $Sync.Status = "Connecting to Exchange Online for $($TaskArgs.Domain)..."
                # -CommandName limits cmdlet generation to just what we need, so the
                #   first call doesn't trigger a large auto-module load (the hang point).
                # -DisableWAM avoids the WAM/window-handle path that newer modules
                #   (>=3.9.0) default to, which has no window handle in this runspace.
                Connect-ExchangeOnline -CertificateThumbprint $TaskArgs.Thumbprint -AppId $TaskArgs.AppId -Organization $TaskArgs.Domain -CommandName 'Get-AdminAuditLogConfig' -DisableWAM -ShowBanner:$false -ErrorAction Stop
                $connected = $true
            }
            catch {
                $Sync.Error = "Connect-ExchangeOnline failed: $($_.Exception.Message)"
                $Sync.Done = $true
                return
            }

            try {
                $Sync.Status = 'Querying audit log configuration...'
                $cfg = Get-AdminAuditLogConfig -ErrorAction Stop
                $Sync.Result = @{
                    Domain   = [string]$TaskArgs.Domain
                    Enabled  = [bool]$cfg.UnifiedAuditLogIngestionEnabled
                    OptInRaw = [string]$cfg.UnifiedAuditLogFirstOptInDate
                }
            }
            catch {
                $Sync.Error = "Get-AdminAuditLogConfig failed: $($_.Exception.Message)"
            }
            finally {
                if ($connected) {
                    $Sync.Status = 'Disconnecting...'
                    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop } catch { $Sync.Log += "Exchange disconnect failed: $($_.Exception.Message)`r`n" }
                }
                $Sync.Done = $true
            }
        } `
        -OnProgress {
            param($Sync)
            if ($Sync.Status) { Set-Status $Sync.Status }
        } `
        -OnComplete {
            param($Sync)
            if ($Sync.Log) { $controls.txtWarnings.Text = $Sync.Log }
            if ($Sync.Error) {
                $controls.txtErrors.Text = $Sync.Error
                Set-Status ''
                return
            }
            if (-not $Sync.Result) { Set-Status ''; return }

            $domain  = [string]$Sync.Result.Domain
            $enabled = [bool]$Sync.Result.Enabled
            $statusText = if ($enabled) { 'ENABLED' } else { 'DISABLED' }

            $optInRaw = $Sync.Result.OptInRaw
            $optInDisplay = $null
            if (-not [string]::IsNullOrWhiteSpace([string]$optInRaw)) {
                try {
                    $optInDate = [DateTime]$optInRaw
                    $optInDisplay = $optInDate.ToString('yyyy-MM-dd HH:mm:ss')
                }
                catch {
                    $optInDisplay = [string]$optInRaw
                }
            }

            $msg = if ($enabled) {
                if ($optInDisplay) {
                    "Unified Audit Log is ENABLED for $domain.`r`nFirst opt-in date: $optInDisplay"
                } else {
                    "Unified Audit Log is ENABLED for $domain.`r`nFirst opt-in date: (not recorded)"
                }
            } else {
                $disabledMsg = "Unified Audit Log is DISABLED for $domain."
                if ($optInDisplay) {
                    $disabledMsg += "`r`nPrevious first opt-in date: $optInDisplay"
                }
                $disabledMsg += "`r`n`r`nTo enable, an Exchange admin can run:`r`n  Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled `$true"
                $disabledMsg
            }
            $icon = if ($enabled) { [System.Windows.MessageBoxImage]::Information } else { [System.Windows.MessageBoxImage]::Warning }
            [System.Windows.MessageBox]::Show($msg, 'UAL Status', [System.Windows.MessageBoxButton]::OK, $icon)

            $statusLine = "UAL for ${domain}: $statusText"
            if ($optInDisplay) { $statusLine += " (opt-in: $optInDisplay)" }
            Set-Status $statusLine
        }
})

$controls.btnExit.Add_Click({ $window.Close() })

# Grey/un-grey per-cmdlet option panels as their cmdlet checkboxes change.
# Checked/Unchecked also fire on programmatic changes, so Select Standard /
# Select None need no extra handling.
foreach ($depList in $script:expanderDeps.Values) {
    foreach ($cbName in $depList) {
        if ($controls[$cbName]) {
            $controls[$cbName].Add_Checked({ Update-ExpanderState })
            $controls[$cbName].Add_Unchecked({ Update-ExpanderState })
        }
    }
}

$controls.cbUalAll.Add_Checked({ Update-UalRangeFieldState })
$controls.cbUalAll.Add_Unchecked({ Update-UalRangeFieldState })

$window.Add_Closing({
    if ($script:AsyncJob) {
        $script:AsyncTimer.Stop()
        try { $script:AsyncJob.PowerShell.Stop() } catch { Write-Warning "Background task stop failed: $($_.Exception.Message)" }
        try { $script:AsyncJob.Runspace.Close() } catch { Write-Warning "Background runspace close failed: $($_.Exception.Message)" }
        $script:AsyncJob = $null
    }
})

# ----------------------------------------
# Temp script cleanup
# ----------------------------------------
# Execute / Install / Uninstall write generated .ps1 files to %TEMP% and launch
# them in separate -NoExit windows, so they can't be deleted inline. Sweep
# leftovers from previous runs at startup. The age guard avoids deleting a file
# that a window just launched (or a concurrent GUI instance) may still be reading.
function Remove-StaleTempScript {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Low')]
    param()
    $patterns = @(
        'M365_GUI_Graph_*.ps1',
        'M365_GUI_EXO_*.ps1',
        'M365_App_Install_*.ps1',
        'M365_App_Uninstall_*.ps1'
    )
    $cutoff = (Get-Date).AddMinutes(-10)
    foreach ($pattern in $patterns) {
        Get-ChildItem -Path $env:TEMP -Filter $pattern -File -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt $cutoff } |
            ForEach-Object { if ($PSCmdlet.ShouldProcess($_.FullName, "Remove stale temporary script")) { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue } }
    }
}

# Keep new validation messages visible even when the user collapsed the panel.
foreach ($name in 'txtErrors','txtWarnings') {
    $controls[$name].Add_TextChanged({
        if (-not [string]::IsNullOrWhiteSpace($this.Text)) { $controls.expValidation.IsExpanded = $true }
    })
}

# ----------------------------------------
# Initial state
# ----------------------------------------
Remove-StaleTempScript
$script:tenantConfigs = @()
Update-TenantList
Update-ExpanderState
Update-UalRangeFieldState

[void]$window.ShowDialog()
) { $errs += 'Graph UAL: search name must contain 1-80 letters, digits, underscores or hyphens.' }
    if ($graphResume) {
        $parsedId = [guid]::Empty
        if (-not [guid]::TryParseExact($searchId, 'D', [ref]$parsedId) -or $parsedId -eq [guid]::Empty) { $errs += 'Graph UAL: enter a nonempty existing search GUID.' }
        if ($pullAll -or $startDt -or $endDt -or $daysRaw -or $quickUal -or $controls.txtGlobalUserId.Text.Trim() -or $controls.txtUalOperations.Text.Trim() -or $controls.txtUalIp.Text.Trim() -or $controls.txtUalService.Text.Trim() -or $controls.txtUalKeyword.Text.Trim() -or $controls.txtUalRecordType.Text.Trim() -or $controls.txtUalObjectId.Text.Trim()) {
            $errs += 'Graph UAL resume: clear dates, Quick UAL and all search filters including global UserIds; existing search scope cannot be changed.'
        }
        $warns += 'Graph UAL resume: verify original search scope and choose the original API endpoint.'
    }
    if ($searchName -and -not ($graphResume -or ($ualRange -and -not $quickUal -and $exoSelected -notcontains 'Get-UAL'))) { $errs += 'Graph UAL search name requires a Graph date range or existing search ID.' }
    if ($controls.cbUalAuditDataOnly.IsChecked) {
        if ($quickUal -or (-not $graphResume -and (-not $ualRange -or $exoSelected -contains 'Get-UAL'))) { $errs += 'Graph AuditDataOnly requires a Graph UAL search.' }
        $format = $controls.cmbGlobalOutput.SelectedItem.Content
        if ($format -and $format -ne 'JSON') { $errs += 'Graph AuditDataOnly is supported as a switch for JSON output only.' }
        $warns += 'Graph AuditDataOnly removes outer audit record metadata.'
    }
    if ($quickUal) {
        if (-not $ualRange) { $errs += 'Quick UAL: select a date range or last N days.' }
        if ($controls.txtUalIp.Text.Trim() -or $controls.txtUalService.Text.Trim() -or $controls.txtUalKeyword.Text.Trim() -or $controls.txtUalRecordType.Text.Trim() -or $controls.txtUalObjectId.Text.Trim()) {
            $errs += 'Quick UAL does not support Graph IP, service, keyword, record type or object ID filters. Clear those filters or uncheck Quick UAL.'
        }
        if ($controls.cmbGlobalOutput.SelectedItem.Content -eq 'JSONL') { $errs += 'Quick UAL supports CSV, JSON or SOF-ELK, not JSONL.' }
        $warns += 'Quick UAL is limited to 5000 results per operation; upstream can log errors without throwing. Review logs and use full UAL for exhaustive acquisition.'
    }

    if (-not $exoSelected -and -not $graphSelected -and -not $ualRange) {
        $warns += 'No log collections selected.'
    }

    $mailItemIps = Split-MultiValue $controls.txtMailItemsIp.Text
    if ($mailItemIps.Count -gt 1 -and (@('Get-Sessions','Get-MessageIDs') | Where-Object { $exoSelected -contains $_ })) {
        $warns += "Get-Sessions/Get-MessageIDs -IP accepts a single IP only; using the first ($($mailItemIps[0]))."
    }

    $maxEventsRaw = $controls.txtUalMaxEvents.Text.Trim()
    if ($ualRange -and -not $quickUal -and $controls.cbUalSplitFiles.IsChecked -and $maxEventsRaw) {
        $maxEventsVal = 0
        if (-not [int]::TryParse($maxEventsRaw, [ref]$maxEventsVal) -or $maxEventsVal -le 0) {
            $errs += "UAL: MaxEventsPerFile must be a single positive integer (got '$maxEventsRaw')."
        }
    }

    $numericInputs = @()
    if ($exoSelected -contains 'Get-UAL') {
        $numericInputs += @{ Label = 'UAL Interval'; Value = $controls.txtUalClassicInterval.Text }
        $numericInputs += @{ Label = 'UAL TargetEventsPerWindow'; Value = $controls.txtUalClassicTargetEvents.Text }
    }
    if ($graphSelected -contains 'Get-SecurityAlerts') {
        $numericInputs += @{ Label = 'Security alerts DaysBack'; Value = $controls.txtSecAlertDaysBack.Text }
    }
    foreach ($entry in $numericInputs) {
        if ($entry.Value) {
            try { $null = ConvertTo-MegPositiveInteger $entry.Value }
            catch { $errs += "$($entry.Label): enter a positive integer." }
        }
    }

    $controls.txtErrors.Text = ($errs -join [Environment]::NewLine)
    if ($errs.Count -gt 0) {
        $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
        return $null
    }

    $graphSb        = New-Object System.Text.StringBuilder
    $exoSb          = New-Object System.Text.StringBuilder
    $graphPreviewSb = New-Object System.Text.StringBuilder
    $exoPreviewSb   = New-Object System.Text.StringBuilder

    if ($graphSelected.Count -gt 0 -or ($ualRange -and -not $quickUal)) {
        $connectLine = "Connect-MgGraph -ClientId $(Format-MegLiteral $appId) -TenantId $(Format-MegLiteral $tenantId) -CertificateThumbprint $(Format-MegLiteral $thumbprint) -NoWelcome"
        [void]$graphSb.AppendLine($connectLine)
        [void]$graphSb.AppendLine('')
        [void]$graphPreviewSb.AppendLine($connectLine)
        [void]$graphPreviewSb.AppendLine('')
        foreach ($cmd in $graphSelected) {
            $skip = Test-CmdletPrerequisite -Cmdlet $cmd
            if ($skip) { $warns += $skip; continue }
            $own = Get-CmdletOwnFlag -Cmdlet $cmd
            $caps = $script:cmdletCapabilities[$cmd]
            if ($script:cmdletUserIdsFormat[$cmd] -eq 'Single' -and $caps -contains 'UserIds' -and $userList.Count -gt 1) {
                # Module only accepts one user for this cmdlet - emit one command per user
                $gNoUser = Get-GlobalFlag -Cmdlet $cmd -SkipCaps 'UserIds'
                foreach ($u in $userList) {
                    Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label "$cmd ($u)" -Line "$cmd -UserIds $(Format-MegLiteral $u)$gNoUser$own"
                }
            }
            else {
                $g = Get-GlobalFlag -Cmdlet $cmd
                Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label $cmd -Line "$cmd$g$own"
            }
        }
        if ($ualRange -and -not $quickUal) {
            $globalFlag = Get-GlobalFlag -Cmdlet 'Get-UALGraph'
            $ualFlags = Get-UalOptionFlag
            $customOpsList = Split-MultiValue $controls.txtUalOperations.Text -CommaOnly
            $opsTail = if ($customOpsList.Count -gt 0) { " -Operations $(Format-PsArray $customOpsList)" } else { '' }
            $startArg = if ($ualRange.IsExpr) { $ualRange.Start } else { "$(Format-MegLiteral ($ualRange.Start))" }
            $ualLine  = "Get-UALGraph -SearchName SearchName-UAL-$($ualRange.Label) -StartDate $startArg"
            if ($ualRange.End) { $ualLine += " -EndDate $(Format-MegLiteral ($ualRange.End))" }
            $ualLine += $globalFlag + $ualFlags + $opsTail
            Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label "Get-UALGraph $($ualRange.Label)" -Line $ualLine
        }
        [void]$graphSb.AppendLine('')
        [void]$graphSb.AppendLine('Disconnect-MgGraph')
        [void]$graphPreviewSb.AppendLine('')
        [void]$graphPreviewSb.AppendLine('Disconnect-MgGraph')
    }

    if ($exoSelected.Count -gt 0 -or ($quickUal -and $ualRange)) {
        $exoConnect = "Connect-ExchangeOnline -CertificateThumbprint $(Format-MegLiteral $thumbprint) -AppId $(Format-MegLiteral $appId) -Organization $(Format-MegLiteral $domain)"
        [void]$exoSb.AppendLine($exoConnect)
        [void]$exoSb.AppendLine('')
        [void]$exoPreviewSb.AppendLine($exoConnect)
        [void]$exoPreviewSb.AppendLine('')
        foreach ($cmd in $exoSelected) {
            $skip = Test-CmdletPrerequisite -Cmdlet $cmd
            if ($skip) { $warns += $skip; continue }
            $own = Get-CmdletOwnFlag -Cmdlet $cmd
            $caps = $script:cmdletCapabilities[$cmd]
            $dateTail = if ($cmd -eq 'Get-MessageTraceLog' -and $userList.Count -gt 0) {
                ' -StartDate (Get-Date).AddDays(-90) -EndDate (Get-Date)'
            } else { '' }
            if ($script:cmdletUserIdsFormat[$cmd] -eq 'Single' -and $caps -contains 'UserIds' -and $userList.Count -gt 1) {
                # Module only accepts one user for this cmdlet - emit one command per user
                $gNoUser = Get-GlobalFlag -Cmdlet $cmd -SkipCaps 'UserIds'
                foreach ($u in $userList) {
                    Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label "$cmd ($u)" -Line "$cmd -UserIds $(Format-MegLiteral $u)$gNoUser$own$dateTail"
                }
            }
            else {
                $g = Get-GlobalFlag -Cmdlet $cmd
                Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label $cmd -Line "$cmd$g$own$dateTail"
            }
        }
        [void]$exoSb.AppendLine('')
        if ($quickUal -and $ualRange) {
            $quickOps = Split-MultiValue $controls.txtUalOperations.Text -CommaOnly
            if ($quickOps.Count -eq 0) { $quickOps = Split-MultiValue $ualOperationsListText -CommaOnly }
            $startArg = if ($ualRange.IsExpr) { $ualRange.Start } else { "$(Format-MegLiteral ($ualRange.Start))" }
            $quickLine = "Get-QuickUALOperations -Operations $(Format-PsArray $quickOps) -StartDate $startArg -MaxResults 5000"
            if ($ualRange.End) { $quickLine += " -EndDate $(Format-MegLiteral ($ualRange.End))" }
            $quickLine += Get-GlobalFlag -Cmdlet 'Get-QuickUALOperations'
            Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label 'Quick UAL (limited triage; completeness unverified)' -Line $quickLine
        }
        [void]$exoSb.AppendLine('Disconnect-ExchangeOnline -Confirm:$false')
        [void]$exoPreviewSb.AppendLine('')
        [void]$exoPreviewSb.AppendLine('Disconnect-ExchangeOnline -Confirm:$false')
    }

    $previewSb = New-Object System.Text.StringBuilder
    if ($graphPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('# --- Graph window ---')
        [void]$previewSb.Append($graphPreviewSb.ToString())
    }
    if ($graphPreviewSb.Length -gt 0 -and $exoPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('')
    }
    if ($exoPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('# --- EXO window ---')
        [void]$previewSb.Append($exoPreviewSb.ToString())
    }

    $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
    [pscustomobject]@{
        Preview = $previewSb.ToString()
        TenantId = $tenantId
        AppId = $appId
        OutputRoot = $outputRoot
        CertificateThumbprint = $thumbprint
        PrimaryDomain = $domain
        Graph   = $graphSb.ToString()
        Exo     = $exoSb.ToString()
    }
}

function Format-StagedCommand {
    param(
        [string]$Body,
        [ValidateSet('Graph','Exo')][string]$Phase = 'Graph',
        [string]$RunStamp,
        [string]$CaseReference = '',
        [string]$Examiner = ''
    )

    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0) { return $Body }
    $tenantDir     = Join-Path $ConfigRoot $script:tenantConfigs[$idx].FolderName
    $tenantDirLit  = Format-MegLiteral $tenantDir
    $outputRootLit = Format-MegLiteral $controls.txtOutputDir.Text
    if (-not $RunStamp) { $RunStamp = Get-Date -Format 'yyyyMMdd_HHmmss' }

    $modules = if ($Phase -eq 'Graph') {
        @('Microsoft.Graph.Authentication','Microsoft-Extractor-Suite')
    } else {
        @('ExchangeOnlineManagement','Microsoft-Extractor-Suite')
    }
    $moduleList = ($modules | ForEach-Object { "'$_'" }) -join ','

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("`$Host.UI.RawUI.WindowTitle = 'M365 GUI - $Phase'")
    [void]$sb.AppendLine("`$ErrorActionPreference = 'Stop'")
    foreach ($helper in 'Get-MegReportOutput','Write-MegCollectionReport','Protect-MegReportText') {
        [void]$sb.AppendLine("function $helper {")
        [void]$sb.AppendLine((Get-Command $helper -CommandType Function).Definition)
        [void]$sb.AppendLine('}')
    }
    [void]$sb.AppendLine("`$megPhaseStart = [datetime]::UtcNow")
    [void]$sb.AppendLine("`$script:megCommandResults = @()")
    $plannedCount = [regex]::Matches($Body, '(?m)^# MEG-REPORT-COMMAND\r?$').Count
    [void]$sb.AppendLine("try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { Write-Warning `"Execution policy change failed: `$(`$_.Exception.Message)`" }")
    [void]$sb.AppendLine("if (`$PSVersionTable.PSEdition -eq 'Core') {")
    [void]$sb.AppendLine("    # Make Windows PowerShell CurrentUser modules visible when running under pwsh")
    [void]$sb.AppendLine("    `$winPsUserModules = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WindowsPowerShell\Modules'")
    [void]$sb.AppendLine("    if ((Test-Path `$winPsUserModules) -and `$env:PSModulePath -notlike `"*`$winPsUserModules*`") { `$env:PSModulePath += ';' + `$winPsUserModules }")
    [void]$sb.AppendLine("}")
    [void]$sb.AppendLine("`$runStamp   = $(Format-MegLiteral $RunStamp)")
    [void]$sb.AppendLine("`$tenantDir  = $tenantDirLit")
    [void]$sb.AppendLine("`$outputRoot = $outputRootLit")
    [void]$sb.AppendLine("`$stagingDir = Join-Path `$tenantDir ('_staging\' + `$runStamp + '_$Phase')")
    [void]$sb.AppendLine("`$finalDir   = Join-Path `$outputRoot (`$runStamp + '\$Phase')")
    [void]$sb.AppendLine("if (Test-Path -LiteralPath `$stagingDir -ErrorAction Stop) { throw `"Staging directory already exists: `$stagingDir`" }")
    [void]$sb.AppendLine("New-Item -ItemType Directory -Path `$stagingDir -ErrorAction Stop | Out-Null")
    [void]$sb.AppendLine("New-Item -ItemType Directory -Path `$finalDir   -Force | Out-Null")
    [void]$sb.AppendLine("`$script:m365Failures = @()")
    [void]$sb.AppendLine("try {")
    [void]$sb.AppendLine("foreach (`$m in $moduleList) {")
    [void]$sb.AppendLine("    try { Import-Module `$m -ErrorAction Stop } catch { Write-Host `"[ERROR] Could not import `$m; raw diagnostic omitted.`" -ForegroundColor Red; throw }")
    [void]$sb.AppendLine("}")
    [void]$sb.AppendLine("Set-Location -LiteralPath `$stagingDir -ErrorAction Stop")
    [void]$sb.Append($Body)
    [void]$sb.AppendLine("} catch {")
    [void]$sb.AppendLine("    `$script:m365Failures += 'Phase initialization or cleanup'")
    [void]$sb.AppendLine("    Write-Host '[ERROR] Phase failed; raw diagnostic omitted.' -ForegroundColor Red")
    [void]$sb.AppendLine("} finally {")
    [void]$sb.AppendLine("    try {")
    [void]$sb.AppendLine("    Set-Location -LiteralPath `$tenantDir -ErrorAction Stop")
    [void]$sb.AppendLine("    foreach (`$item in @(Get-ChildItem -LiteralPath `$stagingDir -Force -ErrorAction Stop)) {")
    [void]$sb.AppendLine("        `$destination = Join-Path `$finalDir `$item.Name")
    [void]$sb.AppendLine("        if (Test-Path -LiteralPath `$destination -ErrorAction Stop) { throw `"Evidence destination already exists: `$destination`" }")
    [void]$sb.AppendLine("        Move-Item -LiteralPath `$item.FullName -Destination `$destination -ErrorAction Stop")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    if (Get-ChildItem -LiteralPath `$stagingDir -Force -ErrorAction Stop) {")
    [void]$sb.AppendLine("        Write-Host `"[WARN] Some files could not be moved and remain in: `$stagingDir`" -ForegroundColor Yellow")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Evidence transfer incomplete'")
    [void]$sb.AppendLine("    } else {")
    [void]$sb.AppendLine("        [System.IO.Directory]::Delete(`$stagingDir, `$false)")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    } catch {")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Evidence transfer failed'")
    [void]$sb.AppendLine("        Write-Host `"[ERROR] Evidence transfer failed; inspect staging directory `$stagingDir. Raw diagnostic omitted.`" -ForegroundColor Red")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    try {")
    [void]$sb.AppendLine("        `$megOutput = Get-MegReportOutput -Path `$finalDir")
    [void]$sb.AppendLine("        if (-not `$megOutput.EnumerationComplete) { `$script:m365Failures += 'Output enumeration incomplete' }")
    [void]$sb.AppendLine("        if (`$script:megCommandResults.Count -lt $plannedCount) { `$script:m365Failures += 'Not all planned commands attempted' }")
    [void]$sb.AppendLine("        `$megEnd = [datetime]::UtcNow")
    [void]$sb.AppendLine("        `$megReport = [ordered]@{ SchemaVersion = 1; ToolVersion = '$script:MegVersion'; CollectionId = `$runStamp; Phase = '$Phase'; CaseReference = $(Format-MegLiteral (Protect-MegReportText $CaseReference)); Examiner = $(Format-MegLiteral (Protect-MegReportText $Examiner)); ConfiguredTenantId = $(Format-MegLiteral ([string]$controls.txtTenantId.Text)); ConfiguredAppId = $(Format-MegLiteral ([string]$controls.txtAppId.Text)); StartedUtc = `$megPhaseStart.ToString('o'); EndedUtc = `$megEnd.ToString('o'); DurationSeconds = [math]::Round((`$megEnd - `$megPhaseStart).TotalSeconds,3); Runtime = `$PSVersionTable.PSVersion.ToString(); Modules = @(Get-Module | ForEach-Object { [pscustomobject]@{ Name = `$_.Name; Version = `$_.Version.ToString() } }); PlannedCommandCount = $plannedCount; NotAttemptedCount = [math]::Max(0, $plannedCount - `$script:megCommandResults.Count); Commands = @(`$script:megCommandResults); Failures = @(`$script:m365Failures | ForEach-Object { Protect-MegReportText `$_ }); Output = `$megOutput; StagingRemains = (Test-Path -LiteralPath `$stagingDir); Status = if (`$script:m365Failures.Count -or -not `$megOutput.EnumerationComplete -or `$script:megCommandResults.Count -lt $plannedCount) { 'IncompleteOrErrors' } else { 'NoReportedErrors' }; Completeness = 'Not independently verified'; Integrity = 'Not assessed' }")
    [void]$sb.AppendLine("        Write-MegCollectionReport -Path `$finalDir -Report `$megReport")
    [void]$sb.AppendLine("    } catch {")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Collection report generation failed'")
    [void]$sb.AppendLine("        Write-Warning 'Collection report could not be fully written; existing files were not overwritten.'")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    Write-Host `"$Phase output destination: `$finalDir`"")
    [void]$sb.AppendLine("    if (`$script:m365Failures.Count -gt 0) {")
    [void]$sb.AppendLine("        Write-Host ''")
    [void]$sb.AppendLine("        Write-Host `"[SUMMARY] `$(`$script:m365Failures.Count) failure(s) recorded in $Phase phase:`" -ForegroundColor Yellow")
    [void]$sb.AppendLine("        `$script:m365Failures | ForEach-Object { Write-Host ('  - ' + (Protect-MegReportText `$_)) -ForegroundColor Yellow }")
    [void]$sb.AppendLine("        throw 'Collection phase incomplete; review errors and retained staging files.'")
    [void]$sb.AppendLine("    } else {")
    [void]$sb.AppendLine("        Write-Host `"[SUMMARY] All $Phase cmdlets completed without reported errors; validate collection completeness separately.`" -ForegroundColor Green")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("}")
    $sb.ToString()
}

# ----------------------------------------
# Module management helpers (M.E.G Setup tab)
# Pure PowerShellGet logic - no $controls/WPF. Injected into the setup worker
# runspace by name; keep param() inside the body (rehydration/tests rely on it).
# ----------------------------------------
function Get-GraphSubmoduleName {
    param([Parameter(Mandatory)][ValidateSet('Graph','Beta')][string]$Family)

    $all = @(Get-InstalledModule -Name 'Microsoft.Graph.*' -ErrorAction SilentlyContinue)
    $names = switch ($Family) {
        'Graph' { $all | Where-Object { $_.Name -notlike 'Microsoft.Graph.Beta*' } }
        'Beta'  { $all | Where-Object { $_.Name -like 'Microsoft.Graph.Beta.*' } }
    }
    # Authentication last: every other submodule depends on it, so it must be
    # uninstalled after them
    ,@($names | Select-Object -ExpandProperty Name -Unique | Sort-Object |
        Sort-Object { if ($_ -eq 'Microsoft.Graph.Authentication') { 1 } else { 0 } })
}

function Get-ModuleUpdateStatus {
    param([Parameter(Mandatory)][string]$Name)

    # PowerShellGet Version values can be strings with prerelease suffixes;
    # strip the suffix and cast defensively
    $toVersion = {
        param($v)
        $base = ("$v" -split '-')[0]
        $out = $null
        if ([version]::TryParse($base, [ref]$out)) { $out } else { $null }
    }

    $installed = @(Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue |
        Sort-Object { & $toVersion $_.Version } -Descending)
    $highest = if ($installed.Count -gt 0) { $installed[0] } else { $null }

    $scope = $null
    if ($installed.Count -gt 0) {
        $scopes = @($installed | ForEach-Object {
            if ("$($_.InstalledLocation)" -like "$env:ProgramFiles*") { 'AllUsers' } else { 'CurrentUser' }
        } | Select-Object -Unique)
        if ($scopes.Count -gt 1) { $scope = 'Mixed' } else { $scope = $scopes[0] }
    }

    $found = $null
    try { $found = Find-Module -Name $Name -Repository PSGallery -ErrorAction Stop }
    catch { $found = $null }

    $latestV  = if ($found)   { & $toVersion $found.Version }   else { $null }
    $highestV = if ($highest) { & $toVersion $highest.Version } else { $null }

    $status =
        if ($installed.Count -eq 0) { 'NotInstalled' }
        elseif (-not $found)        { 'GalleryUnreachable' }
        elseif ($latestV -and $highestV) {
            if ($latestV -gt $highestV) { 'UpdateAvailable' } else { 'Current' }
        }
        else {
            # Unparseable version on either side: fall back to string equality
            if ("$($found.Version)" -eq "$($highest.Version)") { 'Current' } else { 'UpdateAvailable' }
        }

    @{
        Name              = $Name
        InstalledVersions = @($installed | ForEach-Object { "$($_.Version)" })
        HighestInstalled  = if ($highest) { "$($highest.Version)" } else { $null }
        Scope             = $scope
        Latest            = if ($found) { "$($found.Version)" } else { $null }
        Status            = $status
        StaleCount        = [Math]::Max(0, $installed.Count - 1)
    }
}

function Remove-OldModuleVersion {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$KeepVersion,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $removed = 0
    $warned  = 0
    $all = @()
    try { $all = @(Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue) }
    catch {
        [void]$Log.AppendLine("[WARN] $Name : could not enumerate installed versions - $($_.Exception.Message)")
        $warned++
    }
    foreach ($m in $all) {
        if ("$($m.Version)" -eq $KeepVersion) { continue }
        if (-not $PSCmdlet.ShouldProcess("$Name $($m.Version)", "Remove superseded module version")) { continue }
        try {
            Uninstall-Module -Name $Name -RequiredVersion "$($m.Version)" -Force -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $Name $($m.Version) removed (superseded by $KeepVersion).")
            $removed++
        }
        catch {
            [void]$Log.AppendLine("[WARN] $Name $($m.Version) could not be removed - $($_.Exception.Message) If this is the Program Files copy, remove it from an elevated session.")
            $warned++
        }
    }
    @{ Removed = $removed; Warned = $warned }
}

function Invoke-ModuleUpdate {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $status = Get-ModuleUpdateStatus -Name $Name

    switch ($status.Status) {
        'NotInstalled' {
            [void]$Log.AppendLine("[SKIP] $Name not installed - use Install Selected first.")
            return
        }
        'GalleryUnreachable' {
            [void]$Log.AppendLine("[WARN] $Name : could not query PSGallery for the latest version.")
            return
        }
        'UpdateAvailable' {
            [void]$Log.AppendLine("[RUN]  Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber  ($($status.HighestInstalled) -> $($status.Latest))")
            Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $Name updated $($status.HighestInstalled) -> $($status.Latest).")
            if ($status.Scope -in @('AllUsers','Mixed')) {
                [void]$Log.AppendLine("[WARN] $Name $($status.HighestInstalled) also exists in Program Files (AllUsers); the new CurrentUser $($status.Latest) takes precedence. Remove the old copy from an elevated session.")
            }
            [void](Remove-OldModuleVersion -Name $Name -KeepVersion $status.Latest -Log $Log)
        }
        'Current' {
            [void]$Log.AppendLine("[SKIP] $Name already current at $($status.HighestInstalled).")
            if ($status.StaleCount -gt 0) {
                [void]$Log.AppendLine("[RUN]  Removing $($status.StaleCount) stale version(s) of $Name.")
                [void](Remove-OldModuleVersion -Name $Name -KeepVersion $status.HighestInstalled -Log $Log)
            }
        }
    }

    # Graph meta-modules: also sweep stale versions of every installed submodule
    $family = $null
    if ($Name -eq 'Microsoft.Graph') { $family = 'Graph' }
    elseif ($Name -eq 'Microsoft.Graph.Beta') { $family = 'Beta' }
    if ($family) {
        foreach ($sub in (Get-GraphSubmoduleName -Family $family)) {
            $subAll = @(Get-InstalledModule -Name $sub -AllVersions -ErrorAction SilentlyContinue |
                Sort-Object { [version](("$($_.Version)" -split '-')[0]) } -Descending)
            if ($subAll.Count -gt 1) {
                [void](Remove-OldModuleVersion -Name $sub -KeepVersion "$($subAll[0].Version)" -Log $Log)
            }
        }
    }
}

function Invoke-ModuleUninstall {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $family = $null
    if ($Name -eq 'Microsoft.Graph') { $family = 'Graph' }
    elseif ($Name -eq 'Microsoft.Graph.Beta') { $family = 'Beta' }

    # Meta-modules first (submodules are their dependencies), Authentication
    # last (everything depends on it) - Get-GraphSubmoduleName orders it last
    $targets = @($Name)
    if ($family) {
        $subs = Get-GraphSubmoduleName -Family $family
        if ($family -eq 'Graph') {
            $betaRemains = @(Get-InstalledModule -Name 'Microsoft.Graph.Beta*' -ErrorAction SilentlyContinue).Count -gt 0
            if ($betaRemains -and ($subs -contains 'Microsoft.Graph.Authentication')) {
                $subs = @($subs | Where-Object { $_ -ne 'Microsoft.Graph.Authentication' })
                [void]$Log.AppendLine("[INFO] Keeping Microsoft.Graph.Authentication - installed Microsoft.Graph.Beta modules depend on it.")
            }
        }
        elseif ($family -eq 'Beta') {
            # If no non-Beta Graph module remains, Authentication would be orphaned
            $graphRemains = @(Get-InstalledModule -Name 'Microsoft.Graph' -ErrorAction SilentlyContinue).Count -gt 0 -or
                            @(Get-GraphSubmoduleName -Family 'Graph' | Where-Object { $_ -ne 'Microsoft.Graph.Authentication' }).Count -gt 0
            if (-not $graphRemains -and @(Get-InstalledModule -Name 'Microsoft.Graph.Authentication' -ErrorAction SilentlyContinue).Count -gt 0) {
                $subs = @($subs) + @('Microsoft.Graph.Authentication')
            }
        }
        [void]$Log.AppendLine("[INFO] $Name is a meta-module - also removing $(@($subs).Count) submodule(s).")
        $targets = @($targets) + @($subs)
    }

    foreach ($t in $targets) {
        if (-not (Get-InstalledModule -Name $t -ErrorAction SilentlyContinue)) {
            [void]$Log.AppendLine("[SKIP] $t not installed.")
            continue
        }
        if (-not $PSCmdlet.ShouldProcess($t, "Uninstall all module versions")) { continue }
        try {
            Uninstall-Module -Name $t -AllVersions -Force -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $t uninstalled.")
        }
        catch {
            # One stuck version must not keep the rest installed - retry per version
            $failedCount = 0
            foreach ($v in @(Get-InstalledModule -Name $t -AllVersions -ErrorAction SilentlyContinue)) {
                try { Uninstall-Module -Name $t -RequiredVersion "$($v.Version)" -Force -ErrorAction Stop }
                catch {
                    $failedCount++
                    [void]$Log.AppendLine("[WARN] $t $($v.Version) could not be removed - $($_.Exception.Message) If this is the Program Files copy, remove it from an elevated session.")
                }
            }
            if ($failedCount -eq 0) { [void]$Log.AppendLine("[OK]   $t uninstalled (per-version).") }
        }
    }
}

function ConvertTo-MegModuleStatusRow {
    param([hashtable]$Status)
    [pscustomobject]@{
        Name = [string]$Status.Name
        Installed = if ($Status.HighestInstalled) { [string]$Status.HighestInstalled } else { 'Not detected' }
        Scope = if ($Status.Scope) { [string]$Status.Scope } else { '-' }
        Latest = if ($Status.Latest) { [string]$Status.Latest } else { 'Unknown' }
        Status = switch ($Status.Status) {
            'Current' { 'Current' }
            'UpdateAvailable' { 'Update available' }
            'NotInstalled' { 'Not detected' }
            'GalleryUnreachable' { 'Gallery unreachable' }
            default { 'Unverified' }
        }
    }
}

function Invoke-SetupAction {
    param([ValidateSet('Install','Update','Uninstall','Check')][string]$Action)

    $selected = @()
    if ($Action -eq 'Check') {
        # Check is read-only and surveys everything, regardless of checkboxes
        foreach ($v in $setupItems.Values) { $selected += $v }
    }
    else {
        foreach ($key in $setupItems.Keys) {
            if ($controls[$key] -and $controls[$key].IsChecked) {
                $selected += $setupItems[$key]
            }
        }
        if ($selected.Count -eq 0) {
            $controls.txtErrors.Text = 'Nothing selected — tick one or more items in the M.E.G Setup tab.'
            return
        }
    }
    $controls.txtErrors.Text = ''

    if ($Action -ne 'Check') {
        $confirmText = "Run $Action for $($selected.Count) item(s) in this session (CurrentUser scope)?"
        if ($Action -eq 'Update') {
            $confirmText += " Older side-by-side versions are removed after a successful update."
        }
        if ($Action -eq 'Uninstall' -and @($selected | Where-Object { $_.Name -in 'Microsoft.Graph','Microsoft.Graph.Beta' }).Count -gt 0) {
            $confirmText += " Graph meta-modules are removed together with their Microsoft.Graph.* submodules."
        }
        $confirm = [System.Windows.MessageBox]::Show(
            $confirmText,
            "M.E.G Setup - $Action",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Question)
        if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }
    }

    # Flatten selection to plain data for the worker runspace
    $items = @(foreach ($i in $selected) { @{ Name = [string]$i.Name; Type = [string]$i.Type } })

    # The worker runspace does not inherit script functions - ship definitions
    $helpers = @{}
    foreach ($h in @('Get-GraphSubmoduleName','Get-ModuleUpdateStatus','Remove-OldModuleVersion','Invoke-ModuleUpdate','Invoke-ModuleUninstall','ConvertTo-MegModuleStatusRow')) {
        $helpers[$h] = (Get-Command $h -CommandType Function).Definition
    }

    $controls.gridSetupStatus.ItemsSource = $null
    $controls.txtSetupCommands.Text = "# M.E.G Setup - $Action starting..."
    Set-Status "M.E.G Setup: $Action running..."

    Start-AsyncTask `
        -TaskArgs @{ Action = $Action; Items = $items; Helpers = $helpers } `
        -DisableButtons @('btnSetupCheck','btnSetupInstall','btnSetupUpdate','btnSetupUninstall') `
        -Work {
            param($Sync, $TaskArgs)

            $Action = $TaskArgs.Action
            foreach ($kv in $TaskArgs.Helpers.GetEnumerator()) {
                Set-Item -Path "function:$($kv.Key)" -Value ([scriptblock]::Create($kv.Value))
            }
            $log = New-Object System.Text.StringBuilder
            [void]$log.AppendLine("# M.E.G Setup - $Action (CurrentUser scope)")
            [void]$log.AppendLine('')
            if ($Action -eq 'Check') {
                [void]$log.AppendLine("[INFO] GUI PowerShell: $($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)")
                $userModDir = if ($PSVersionTable.PSEdition -eq 'Core') { 'PowerShell\Modules' } else { 'WindowsPowerShell\Modules' }
                [void]$log.AppendLine("[INFO] CurrentUser installs target: $(Join-Path ([Environment]::GetFolderPath('MyDocuments')) $userModDir)")
                if ($PSVersionTable.PSEdition -eq 'Core') {
                    [void]$log.AppendLine("[WARN] M.E.G is running under PowerShell 7 - Setup installs land in Documents\PowerShell\Modules, which the Windows PowerShell 5.1 EXO window cannot see.")
                }
                [void]$log.AppendLine('')
            }
            $Sync.Log = $log.ToString()

            $hasPsItem = $TaskArgs.Items | Where-Object { $_.Type -eq 'Module' -or $_.Type -eq 'Script' }
            if ($hasPsItem -and $Action -ne 'Check') {
                try {
                    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop
                    [void]$log.AppendLine('[INFO] Process execution policy set to Bypass.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] Could not set execution policy: $($_.Exception.Message)")
                }
            }
            if ($hasPsItem) {
                try {
                    Import-Module PackageManagement -ErrorAction Stop
                    Import-Module PowerShellGet     -ErrorAction Stop
                    [void]$log.AppendLine('[INFO] PackageManagement and PowerShellGet imported.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] Could not import PowerShellGet: $($_.Exception.Message)")
                }
            }
            if ($Action -eq 'Install' -and $hasPsItem) {
                try {
                    if (-not (Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue)) {
                        Register-PSRepository -Default
                    }
                    Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction SilentlyContinue
                    [void]$log.AppendLine('[INFO] PSGallery registered and trusted.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] PSGallery setup: $($_.Exception.Message)")
                }
            }
            $Sync.Log = $log.ToString()

            $statusRows = @()
            foreach ($item in $TaskArgs.Items) {
                $name = $item.Name
                $Sync.Status = "M.E.G Setup: $Action $name..."
                try {
                    switch ($item.Type) {
                        'Module' {
                            switch ($Action) {
                                'Install' {
                                    [void]$log.AppendLine("[RUN]  Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber")
                                    $Sync.Log = $log.ToString()
                                    Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name installed.")
                                    # Repeated installs must not accumulate versions
                                    $postStatus = Get-ModuleUpdateStatus -Name $name
                                    if ($postStatus.HighestInstalled) {
                                        [void](Remove-OldModuleVersion -Name $name -KeepVersion $postStatus.HighestInstalled -Log $log)
                                    }
                                }
                                'Update'    { Invoke-ModuleUpdate -Name $name -Log $log }
                                'Uninstall' { Invoke-ModuleUninstall -Name $name -Log $log }
                                'Check' {
                                    $s = Get-ModuleUpdateStatus -Name $name
                                    $statusRows += ConvertTo-MegModuleStatusRow -Status $s
                                    $installedDesc = 'not installed'
                                    if ($s.Status -ne 'NotInstalled') {
                                        $installedDesc = "installed $($s.HighestInstalled) ($($s.Scope))"
                                        if ($s.StaleCount -gt 0) { $installedDesc += " +$($s.StaleCount) stale" }
                                    }
                                    $latestDesc = 'latest ?'
                                    if ($s.Latest) { $latestDesc = "latest $($s.Latest)" }
                                    $verdict = switch ($s.Status) {
                                        'Current'            { 'current' }
                                        'UpdateAvailable'    { "UPDATE AVAILABLE $($s.HighestInstalled) -> $($s.Latest)" }
                                        'NotInstalled'       { '-' }
                                        'GalleryUnreachable' { 'gallery unreachable' }
                                    }
                                    [void]$log.AppendLine(("{0,-28} {1,-38} {2,-16} {3}" -f $name, $installedDesc, $latestDesc, $verdict))
                                    if ($name -in 'Microsoft.Graph','Microsoft.Graph.Beta') {
                                        $fam = 'Graph'
                                        if ($name -eq 'Microsoft.Graph.Beta') { $fam = 'Beta' }
                                        $subs = Get-GraphSubmoduleName -Family $fam
                                        if ($subs.Count -gt 0) {
                                            $staleSubs = 0
                                            foreach ($sub in $subs) {
                                                $staleSubs += [Math]::Max(0, @(Get-InstalledModule -Name $sub -AllVersions -ErrorAction SilentlyContinue).Count - 1)
                                            }
                                            [void]$log.AppendLine(("{0,-28} {1} submodule(s) installed, {2} stale submodule version(s)" -f '', $subs.Count, $staleSubs))
                                        }
                                    }
                                }
                            }
                        }
                        'Script' {
                            switch ($Action) {
                                'Install' {
                                    [void]$log.AppendLine("[RUN]  Install-Script -Name $name -Scope CurrentUser -Force")
                                    $Sync.Log = $log.ToString()
                                    Install-Script -Name $name -Scope CurrentUser -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script installed.")
                                }
                                'Update' {
                                    [void]$log.AppendLine("[RUN]  Install-Script -Name $name -Scope CurrentUser -Force")
                                    $Sync.Log = $log.ToString()
                                    Install-Script -Name $name -Scope CurrentUser -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script updated.")
                                }
                                'Uninstall' {
                                    [void]$log.AppendLine("[RUN]  Uninstall-Script -Name $name -Force")
                                    $Sync.Log = $log.ToString()
                                    Uninstall-Script -Name $name -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script uninstalled.")
                                }
                            }
                        }
                        'Git' {
                            $wingetArgs = switch ($Action) {
                                'Install'   { @('install', $name, '--silent', '--accept-package-agreements', '--accept-source-agreements') }
                                'Update'    { @('upgrade', $name, '--silent', '--accept-package-agreements', '--accept-source-agreements') }
                                'Uninstall' { @('uninstall', $name, '--silent') }
                            }
                            [void]$log.AppendLine("[RUN]  winget $($wingetArgs -join ' ')")
                            $Sync.Log = $log.ToString()
                            $wingetOut = & winget @wingetArgs 2>&1 | Out-String
                            if ($wingetOut.Trim()) { [void]$log.AppendLine($wingetOut.TrimEnd()) }
                            if ($LASTEXITCODE -ne 0) { throw "winget exited with code $LASTEXITCODE" }
                            [void]$log.AppendLine("[OK]   $name ($Action via winget) complete.")
                        }
                    }
                }
                catch {
                    [void]$log.AppendLine("[FAIL] $name : $($_.Exception.Message)")
                    if ($Action -eq 'Check' -and -not @($statusRows | Where-Object { $_.Name -eq $name }).Count) {
                        $statusRows += [pscustomobject]@{ Name = $name; Installed = 'Unknown'; Scope = 'Unknown'; Latest = 'Unknown'; Status = 'Check failed' }
                    }
                }
                $Sync.Log = $log.ToString()
            }

            [void]$log.AppendLine('')
            [void]$log.AppendLine('# Done.')
            $Sync.Log = $log.ToString()
            $Sync.Result = @{ Action = $Action; Rows = @($statusRows) }
            $Sync.Done = $true
        } `
        -OnProgress {
            param($Sync)
            if ($Sync.Status) { Set-Status $Sync.Status }
            if ($Sync.Log -and $controls.txtSetupCommands.Text -ne $Sync.Log) {
                $controls.txtSetupCommands.Text = $Sync.Log
                $controls.txtSetupCommands.ScrollToEnd()
            }
        } `
        -OnComplete {
            param($Sync)
            if ($Sync.Log) {
                $controls.txtSetupCommands.Text = $Sync.Log
                $controls.txtSetupCommands.ScrollToEnd()
            }
            if ($Sync.Error) {
                $controls.txtErrors.Text = "Setup task error: $($Sync.Error)"
                Set-Status ''
            }
            else {
                if ($Sync.Result -and $Sync.Result.Action -eq 'Check') { $controls.gridSetupStatus.ItemsSource = @($Sync.Result.Rows) }
                $actionLabel = if ($Sync.Result -and $Sync.Result.Action) { $Sync.Result.Action } else { 'action' }
                Set-Status "M.E.G Setup: $actionLabel complete."
            }
        }
}

# ----------------------------------------
# Background task plumbing (one task at a time)
# ----------------------------------------
# Pattern: the worker runspace writes plain values (strings/bools/hashtables of
# strings) into a synchronized hashtable; a DispatcherTimer on the UI thread
# polls it. Worker scriptblocks must only reference $Sync and $TaskArgs -
# $controls/$window/$script: variables do not exist in the worker runspace.
$script:AsyncJob   = $null
$script:AsyncTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:AsyncTimer.Interval = [TimeSpan]::FromMilliseconds(250)

function Start-AsyncTask {
    param(
        [Parameter(Mandatory)][scriptblock]$Work,   # param($Sync,$TaskArgs) - runs in background runspace
        [hashtable]$TaskArgs = @{},                 # plain data only
        [string[]]$DisableButtons = @(),
        [scriptblock]$OnProgress = $null,           # param($Sync) - UI thread, every tick
        [scriptblock]$OnComplete = $null            # param($Sync) - UI thread, once
    )

    if ($script:AsyncJob) {
        $controls.txtErrors.Text = 'Another background task is still running.'
        return
    }

    $sync = [hashtable]::Synchronized(@{
        Status = ''      # short transient text for the status bar
        Log    = ''      # full log text (setup actions)
        Done   = $false
        Result = $null   # plain hashtable describing the outcome
        Error  = $null   # terminal error message string
    })

    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.ThreadOptions  = 'ReuseThread'
    $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($Work).AddArgument($sync).AddArgument($TaskArgs)

    foreach ($name in $DisableButtons) {
        if ($controls[$name]) { $controls[$name].IsEnabled = $false }
    }

    $script:AsyncJob = @{
        PowerShell = $ps
        Runspace   = $rs
        Handle     = $ps.BeginInvoke()
        Sync       = $sync
        OnProgress = $OnProgress
        OnComplete = $OnComplete
        Buttons    = $DisableButtons
    }
    $script:AsyncTimer.Start()
}

$script:AsyncTimer.Add_Tick({
    $job = $script:AsyncJob
    if (-not $job) { $script:AsyncTimer.Stop(); return }
    $sync = $job.Sync

    if ($job.OnProgress) { & $job.OnProgress $sync }

    if ($sync.Done -or $job.Handle.IsCompleted) {
        $script:AsyncTimer.Stop()
        $script:AsyncJob = $null
        try { [void]$job.PowerShell.EndInvoke($job.Handle) }
        catch { if (-not $sync.Error) { $sync.Error = $_.Exception.Message } }
        $job.PowerShell.Dispose()
        $job.Runspace.Close()
        $job.Runspace.Dispose()

        foreach ($name in $job.Buttons) {
            if ($controls[$name]) { $controls[$name].IsEnabled = $true }
        }
        Update-TenantButtonState
        if ($job.OnComplete) { & $job.OnComplete $sync }
    }
})

# ----------------------------------------
# Event wiring
# ----------------------------------------
$controls.btnHealthCheck.Add_Click({
    if ($script:AsyncJob) { return }
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) { return }
    $config = $script:tenantConfigs[$idx]
    $output = [string]$controls.txtOutputDir.Text
    $cloud = [bool]$controls.cbHealthCloud.IsChecked
    $healthDefs = @{}
    foreach ($name in 'ConvertTo-MegHealthRow','Get-MegHealthSummary','Test-MegHealthIdentity','Get-MegCertificateHealth','Get-MegOutputHealth','Get-MegPermissionHealth') {
        $healthDefs[$name] = (Get-Command $name -CommandType Function).Definition
    }
    $permissionData = $null
    try { $permissionData = Get-MegHealthReadbackDefinition -InstallerText $installerScriptText }
    catch { Write-Verbose 'Permission read-back definitions unavailable.' }
    $controls.gridHealthResults.ItemsSource = $null
    $controls.txtHealthSummary.Text = 'Checking selected tenant...'
    $argsHealth = @{
        Config = $config; Output = $output; Cloud = $cloud; Definitions = $healthDefs; PermissionData = $permissionData
        GraphSelected = [bool](@(Get-SelectedCommand -Map $graphCommands).Count)
        ExoSelected = [bool](@(Get-SelectedCommand -Map $exoCommands).Count -or $controls.cbUALTriage.IsChecked)
        UalGraph = [bool](-not $controls.cbUALTriage.IsChecked -and ($controls.cbUalAll.IsChecked -or $controls.dpUalStart.SelectedDate -or $controls.dpUalEnd.SelectedDate -or $controls.txtUalDaysBack.Text.Trim()))
    }
    # Prevent tenant selection and competing authentication/setup while the worker is active.
    Start-AsyncTask -TaskArgs $argsHealth -DisableButtons @('btnHealthCheck','cmbTenant','btnRefresh','btnTestUal','btnUninstall','btnInstall','btnBuild','btnExecute','btnSetupCheck','btnSetupInstall','btnSetupUpdate','btnSetupUninstall','txtOutputDir','cbHealthCloud') -Work {
        param($Sync,$TaskArgs)
        $ProgressPreference = 'SilentlyContinue'
        try {
            foreach ($entry in $TaskArgs.Definitions.GetEnumerator()) { Set-Item -LiteralPath ("Function:\" + $entry.Key) -Value ([scriptblock]::Create($entry.Value)) -ErrorAction Stop }
            $c = $TaskArgs.Config
            $rows = New-Object 'System.Collections.Generic.List[object]'
            $rows.Add((Test-MegHealthIdentity $c))
            foreach ($row in @(Get-MegCertificateHealth -Thumbprint ([string]$c.CertificateThumbprint))) { $rows.Add($row) }
            foreach ($row in @(Get-MegOutputHealth -Path $TaskArgs.Output)) { $rows.Add($row) }
            $Sync.Status = 'Checking modules and runtime...'
            foreach ($module in 'Microsoft.Graph.Authentication','ExchangeOnlineManagement','Microsoft-Extractor-Suite') {
                $needed = $module -eq 'Microsoft-Extractor-Suite' -or ($module -eq 'Microsoft.Graph.Authentication' -and ($TaskArgs.GraphSelected -or $TaskArgs.UalGraph -or $TaskArgs.Cloud)) -or ($module -eq 'ExchangeOnlineManagement' -and ($TaskArgs.ExoSelected -or $TaskArgs.Cloud))
                try {
                    $found = Get-Module -ListAvailable -Name $module -ErrorAction Stop | Sort-Object Version -Descending | Select-Object -First 1
                    if ($found) { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status 'PASS' -Detail ("Discovered version " + $found.Version + '; discovery only, not import or cmdlet availability.'))) }
                    else { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status $(if ($needed) {'FAIL'} else {'WARN'}) -Detail 'Not discovered in current module paths.')) }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status 'UNVERIFIED' -Detail 'Module discovery failed.')) }
            }
            $pwsh = Get-Command pwsh.exe -ErrorAction SilentlyContinue
            if ($TaskArgs.UalGraph -and -not $pwsh) { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'WARN' -Detail 'PowerShell 7 not found; Graph UAL queries may fail under Windows PowerShell 5.1.')) }
            elseif ($pwsh) { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'UNVERIFIED' -Detail 'PowerShell 7 executable discovered; its version and module compatibility were not independently checked.')) }
            else { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'PASS' -Detail 'Windows PowerShell available; no Graph UAL date selection detected.')) }

            $localOK = -not @($rows | Where-Object { $_.Check -in @('Tenant configuration','Local certificate','Private key','Certificate validity') -and $_.Status -in @('FAIL','UNVERIFIED') }).Count
            if (-not $TaskArgs.Cloud -or -not $localOK) {
                $reason = if (-not $TaskArgs.Cloud) { 'Cloud checks not requested.' } else { 'Local identity or certificate prerequisite not verified.' }
                foreach ($check in 'Graph authentication','Application permissions','Exchange authentication','Exchange audit configuration') { $rows.Add((ConvertTo-MegHealthRow -Check $check -Status 'UNVERIFIED' -Detail $reason)) }
            }
            else {
                $Sync.Status = 'Checking Microsoft Graph...'
                $graphAttempted = $false; $permissionRow = $null
                try {
                    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
                    $graphAttempted = $true
                    Connect-MgGraph -ClientId $c.AppId -TenantId $c.TenantId -CertificateThumbprint $c.CertificateThumbprint -ContextScope Process -NoWelcome -ErrorAction Stop | Out-Null
                    $ctx = Get-MgContext -ErrorAction Stop
                    if (-not $ctx -or $ctx.TenantId -ne $c.TenantId -or $ctx.ClientId -ne $c.AppId -or $ctx.AuthType -ne 'AppOnly') {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'FAIL' -Detail 'Authenticated context does not match the configured app-only identity.'))
                    }
                    else {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'PASS' -Detail 'App-only context matches configured tenant and application.'))
                        try {
                            if (-not $TaskArgs.PermissionData) { throw 'Verifier unavailable.' }
                            foreach ($entry in $TaskArgs.PermissionData.Definitions.GetEnumerator()) { Set-Item -LiteralPath ("Function:\" + $entry.Key) -Value ([scriptblock]::Create($entry.Value)) -ErrorAction Stop }
                            $endpoint = 'https://graph.microsoft.com'
                            $appId = ([guid]$c.AppId).ToString()
                            $read = { param($Uri) Invoke-MgGraphRequest -Method GET -Uri $Uri -ErrorAction Stop }
                            $apps = @(Get-MegGraphPage -Uri "$endpoint/v1.0/applications?%24filter=appId%20eq%20%27$appId%27" -Endpoint $endpoint -ReadRequest $read)
                            $principals = @(Get-MegGraphPage -Uri "$endpoint/v1.0/servicePrincipals?%24filter=appId%20eq%20%27$appId%27" -Endpoint $endpoint -ReadRequest $read)
                            if ($apps.Count -ne 1 -or $principals.Count -ne 1 -or $apps[0].appId -ne $appId -or $principals[0].appId -ne $appId) { throw 'Application lookup ambiguous.' }
                            $report = Test-MegPermissionReadback -TenantId $c.TenantId -ApplicationId $appId -ApplicationObjectId $apps[0].id -ServicePrincipalId $principals[0].id -Endpoint $endpoint -Resources $TaskArgs.PermissionData.Resources
                            $permissionRow = Get-MegPermissionHealth $report
                        }
                        catch { $permissionRow = ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Read-only application permission lookup failed or was denied.' }
                    }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'FAIL' -Detail 'Graph import or certificate authentication failed; no raw credential-bearing error displayed.')) }
                finally {
                    if ($graphAttempted) { try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Graph session cleanup' -Status 'WARN' -Detail 'Disconnect could not be confirmed.')) } }
                }
                if (-not $permissionRow) { $permissionRow = ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Graph identity was not verified.' }
                $rows.Add($permissionRow)
                $Sync.Status = 'Checking Exchange Online...'
                $exoAttempted = $false; $auditRow = $null
                try {
                    Import-Module ExchangeOnlineManagement -ErrorAction Stop
                    $connectArgs = @{ CertificateThumbprint = $c.CertificateThumbprint; AppId = $c.AppId; Organization = $c.PrimaryDomain; CommandName = @('Get-AdminAuditLogConfig'); ShowBanner = $false; ErrorAction = 'Stop' }
                    if ((Get-Command Connect-ExchangeOnline -ErrorAction Stop).Parameters.ContainsKey('DisableWAM')) { $connectArgs.DisableWAM = $true }
                    $exoAttempted = $true
                    Connect-ExchangeOnline @connectArgs | Out-Null
                    $connections = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object { $_.AppId -eq $c.AppId -and $_.TenantID -eq $c.TenantId -and $_.CertificateAuthentication -eq $true -and $_.State -eq 'Connected' })
                    if ($connections.Count -ne 1) {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'UNVERIFIED' -Detail 'Connection identity could not be uniquely confirmed; no audit query issued.'))
                    }
                    else {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'PASS' -Detail 'Connection metadata matches configured tenant and certificate application.'))
                        try {
                            $audit = Get-AdminAuditLogConfig -ErrorAction Stop
                            if ($null -eq $audit.UnifiedAuditLogIngestionEnabled) { throw 'Audit status unavailable.' }
                            $auditRow = if ($audit.UnifiedAuditLogIngestionEnabled -eq $true) { ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'PASS' -Detail 'Read-only query succeeded; UAL ingestion enabled.' } else { ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'WARN' -Detail 'Read-only query succeeded; UAL ingestion not enabled.' }
                        }
                        catch { $auditRow = ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'UNVERIFIED' -Detail 'Read-only audit configuration query failed or was denied.' }
                    }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'FAIL' -Detail 'Exchange import, connection or identity query failed.')) }
                finally {
                    if ($exoAttempted) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null } catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange session cleanup' -Status 'WARN' -Detail 'Disconnect could not be confirmed.')) } }
                }
                if (-not $auditRow) { $auditRow = ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'UNVERIFIED' -Detail 'Exchange identity was not verified.' }
                $rows.Add($auditRow)
            }
            $Sync.Result = @{ Rows = @($rows.ToArray()); Summary = Get-MegHealthSummary -Rows $rows.ToArray(); Tenant = [string]$c.PrimaryDomain; CheckedUtc = [datetime]::UtcNow.ToString('u') }
        }
        catch { $Sync.Error = 'Health check interrupted; no complete result is available.' }
        finally { $Sync.Done = $true }
    } -OnProgress {
        param($Sync)
        if ($Sync.Status) { Set-Status $Sync.Status }
    } -OnComplete {
        param($Sync)
        if ($Sync.Error -or -not $Sync.Result) { $controls.txtHealthSummary.Text = 'UNVERIFIED: health check did not complete.' }
        else {
            $controls.gridHealthResults.ItemsSource = @($Sync.Result.Rows)
            $sum = $Sync.Result.Summary
            $controls.txtHealthSummary.Text = '{0} | {1} | {2} | PASS {3}, WARN {4}, FAIL {5}, UNVERIFIED {6}' -f $sum.Overall,$Sync.Result.Tenant,$Sync.Result.CheckedUtc,$sum.Pass,$sum.Warn,$sum.Fail,$sum.Unverified
        }
        Set-Status ''
    }
})

$controls.btnRefresh.Add_Click({ Update-TenantList })
$controls.cmbTenant.Add_SelectionChanged({ Set-TenantField })
$controls.txtOutputDir.Add_TextChanged({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current output path.' })
$controls.cbHealthCloud.Add_Checked({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current options.' })
$controls.cbHealthCloud.Add_Unchecked({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current options.' })

$controls.btnSelectAll.Add_Click({
    $excludeFromSelectAll = @(
        'cbShowMailboxRules',
        'cbMailboxAuditLog',
        'cbUALClassic',
        'cbEmail','cbAttachment','cbShowEmail',
        'cbSessions','cbMessageIDs',
        'cbShowTransportRules',
        'cbMessageTrace'
    )
    foreach ($key in @($exoCommands.Keys) + @($graphCommands.Keys)) {
        if ($excludeFromSelectAll -contains $key) { continue }
        if ($controls[$key]) { $controls[$key].IsChecked = $true }
    }
})

$controls.btnSelectNone.Add_Click({
    foreach ($key in @($exoCommands.Keys) + @($graphCommands.Keys)) {
        if ($controls[$key]) { $controls[$key].IsChecked = $false }
    }
})

$controls.btnBuild.Add_Click({
    $built = Get-CommandText
    if ($null -ne $built) {
        $script:lastBuildResult = $built
        $controls.txtCommands.Text = $built.Preview
    }
})

$controls.btnExecute.Add_Click({
    if (-not $script:lastBuildResult -or
        (-not $script:lastBuildResult.Graph -and -not $script:lastBuildResult.Exo)) {
        $controls.txtErrors.Text = 'Nothing to execute - click Build Commands first.'
        return
    }

    if ($script:lastBuildResult.TenantId -ne $controls.txtTenantId.Text -or $script:lastBuildResult.AppId -ne $controls.txtAppId.Text -or $script:lastBuildResult.OutputRoot -ne $controls.txtOutputDir.Text -or $script:lastBuildResult.CertificateThumbprint -ne $controls.txtThumbprint.Text -or $script:lastBuildResult.PrimaryDomain -ne $controls.txtDomain.Text) {
        $controls.txtErrors.Text = 'Tenant or output changed. Build Commands again before executing.'
        return
    }

    $windowCount = 0
    if ($script:lastBuildResult.Graph) { $windowCount++ }
    if ($script:lastBuildResult.Exo)   { $windowCount++ }

    $prompt = if ($windowCount -eq 2) {
        'Run Graph and Exchange Online in two separate PowerShell windows in parallel?'
    } else {
        'Run the generated commands in a new PowerShell window?'
    }
    $result = [System.Windows.MessageBox]::Show($prompt, 'Execute',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Question)
    if ($result -ne [System.Windows.MessageBoxResult]::Yes) { return }

    $runStamp = (Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N')

    try {
    if ($script:lastBuildResult.Graph) {
        # Get-UALGraph 400s under Windows PowerShell 5.1: ConvertTo-Json serializes the
        # query dates as "\/Date(ms)\/" which the Graph API rejects. PS7 emits ISO 8601,
        # so prefer pwsh for the Graph window when it is installed.
        $graphPsExe = if (Get-Command pwsh.exe -ErrorAction SilentlyContinue) { 'pwsh.exe' } else { 'powershell.exe' }
        if ($graphPsExe -eq 'powershell.exe' -and $script:lastBuildResult.Graph -match 'Get-UALGraph') {
            $controls.txtWarnings.Text = 'PowerShell 7 (pwsh) not found - Get-UALGraph is known to fail with BadRequest under Windows PowerShell 5.1. Install PowerShell 7 to run UAL Graph searches.'
        }
        $tempGraph = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                     "M365_GUI_Graph_$([guid]::NewGuid().ToString('N')).ps1")
        Set-Content -LiteralPath $tempGraph -Value (Format-StagedCommand -Body $script:lastBuildResult.Graph -Phase 'Graph' -RunStamp $runStamp -CaseReference $controls.txtReportCase.Text -Examiner $controls.txtReportExaminer.Text) -Encoding UTF8 -ErrorAction Stop
        Start-Process $graphPsExe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempGraph)) -ErrorAction Stop
    }
    if ($script:lastBuildResult.Exo) {
        $tempExo = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                   "M365_GUI_EXO_$([guid]::NewGuid().ToString('N')).ps1")
        Set-Content -LiteralPath $tempExo -Value (Format-StagedCommand -Body $script:lastBuildResult.Exo -Phase 'Exo' -RunStamp $runStamp -CaseReference $controls.txtReportCase.Text -Examiner $controls.txtReportExaminer.Text) -Encoding UTF8 -ErrorAction Stop
        Start-Process powershell.exe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempExo)) -ErrorAction Stop
    }
    } catch {
        $controls.txtErrors.Text = "Collection launch failed (a prior phase may already be running): $($_.Exception.Message)"
    }
})

$controls.btnInstall.Add_Click({
    try {
        $tempScript = Join-Path $env:TEMP ("M365_App_Install_{0}.ps1" -f ([guid]::NewGuid().ToString('N')))
        Set-Content -LiteralPath $tempScript -Value $installerScriptText -Encoding UTF8 -ErrorAction Stop

        $argList = @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempScript),
                     '-ConfigRoot',('"{0}"' -f $ConfigRoot.TrimEnd('\')))
        if ($NewCert) { $argList += '-NewCert' }

        Start-Process powershell.exe -ArgumentList $argList -ErrorAction Stop
        $controls.txtErrors.Text = ''
        Set-Status 'Installer launched in a new PowerShell window. Click Refresh when it finishes.'
    }
    catch {
        $controls.txtErrors.Text = "Failed to launch installer window: $($_.Exception.Message)"
    }
})

$controls.btnUninstall.Add_Click({
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtErrors.Text = 'Pick a tenant first.'
        return
    }
    $t = $script:tenantConfigs[$idx]
    if (-not $t.AppId -or -not $t.TenantId -or -not $t.CertificateThumbprint) {
        $controls.txtErrors.Text = 'Selected tenant is missing AppId / TenantId / CertificateThumbprint in its config.'
        return
    }
    $parsedApp = [guid]::Empty
    $parsedTenant = [guid]::Empty
    if (-not [guid]::TryParse($t.AppId, [ref]$parsedApp) -or -not [guid]::TryParse($t.TenantId, [ref]$parsedTenant) -or $t.CertificateThumbprint -notmatch '\A[0-9A-Fa-f]{40}\z') {
        $controls.txtErrors.Text = 'Selected tenant has invalid application ID, tenant ID or certificate thumbprint.'
        return
    }
    $tenantFolder = Join-Path $ConfigRoot $t.FolderName
    $domainLabel  = if ($t.PrimaryDomain) { $t.PrimaryDomain } else { $t.FolderName }

    $confirm = [System.Windows.MessageBox]::Show(
        ("Uninstall the M365 App from tenant '{0}'?`r`n`r`nThis deletes the Azure AD application (AppId {1}).`r`nAll local configuration and evidence in '{2}' will be retained.`r`nCloud deletion cannot be undone." -f $domainLabel, $t.AppId, $tenantFolder),
        'Confirm Uninstall',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Warning)
    if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }

    $appIdLit        = $parsedApp.ToString()
    $tenantIdLit     = $parsedTenant.ToString()
    $thumbLit        = $t.CertificateThumbprint.Replace("'", "''")
    $domainLit       = Format-MegLiteral "Uninstall M365 App - tenant $domainLabel"

    $uninstallScript = @"
`$ErrorActionPreference = 'Continue'
Write-Host '============================================================'
Write-Host $domainLit
Write-Host '============================================================'

try {
    Get-Module Microsoft.Graph* | Remove-Module -Force -ErrorAction SilentlyContinue
    Import-Module Microsoft.Graph.Authentication -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Applications  -Force -ErrorAction Stop
}
catch {
    Write-Host "[ERROR] Failed to import Microsoft.Graph modules: `$(`$_.Exception.Message)" -ForegroundColor Red
    Read-Host 'Press Enter to close'
    return
}

Write-Host 'Connecting to Microsoft Graph (cert auth, app-only)...'
try {
    Connect-MgGraph -ClientId '$appIdLit' -TenantId '$tenantIdLit' -CertificateThumbprint '$thumbLit' -NoWelcome -ErrorAction Stop
    `$context = Get-MgContext -ErrorAction Stop
    if (-not `$context -or `$context.TenantId -ne '$tenantIdLit' -or `$context.ClientId -ne '$appIdLit') { throw 'Authenticated tenant or application mismatch; uninstall aborted.' }
    Write-Host '  [OK] Connected as the application (no user sign-in).' -ForegroundColor Green
}
catch {
    Write-Host "[ERROR] Connect-MgGraph (cert) failed: `$(`$_.Exception.Message)" -ForegroundColor Red
    Write-Host '  Cert auth requires Application.ReadWrite.All consent on the app.' -ForegroundColor Yellow
    Read-Host 'Press Enter to close'
    return
}

Write-Host "Looking up application by AppId $appIdLit..."
try {
    `$appResp = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/applications?`$filter=appId eq ''$appIdLit''' -ErrorAction Stop
    `$targetApps = @(`$appResp.value | Where-Object { `$_.appId -eq '$appIdLit' })
    if (`$targetApps.Count -eq 0) {
        Write-Host '[WARN] No application found with that AppId.' -ForegroundColor Yellow
    }
    elseif (`$targetApps.Count -gt 1) {
        Write-Host "[ABORT] Filter returned `$(`$targetApps.Count) applications for one AppId - refusing to delete (safety guard)." -ForegroundColor Red
    }
    else {
        `$app = `$targetApps[0]
        if (`$app.appId -ne '$appIdLit') {
            Write-Host "[ABORT] App `$(`$app.id) appId mismatch (`$(`$app.appId)) - refusing to delete." -ForegroundColor Red
        }
        else {
            Write-Host "Deleting application object `$(`$app.id)..."
            try {
                Invoke-MgGraphRequest -Method DELETE -Uri "https://graph.microsoft.com/v1.0/applications/`$(`$app.id)" -ErrorAction Stop
                Write-Host "  [OK] Application deleted." -ForegroundColor Green
            }
            catch {
                Write-Host "[ERROR] Application delete failed: `$(`$_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}
catch {
    Write-Host "[ERROR] Application lookup failed: `$(`$_.Exception.Message)" -ForegroundColor Red
}

try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Warning "Graph disconnect failed: `$(`$_.Exception.Message)" }

Write-Host ''
Write-Host 'Local configuration and evidence retained. Review the cloud operation result above.'
Read-Host 'Press Enter to close'
"@

    try {
        $tempScript = Join-Path $env:TEMP ("M365_App_Uninstall_{0}.ps1" -f ([guid]::NewGuid().ToString('N')))
        Set-Content -LiteralPath $tempScript -Value $uninstallScript -Encoding UTF8 -ErrorAction Stop
        Start-Process powershell.exe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempScript)) -ErrorAction Stop
        $controls.txtErrors.Text = ''
        Set-Status "Uninstall launched for '$domainLabel'. Click Refresh when it finishes."
    }
    catch {
        $controls.txtErrors.Text = "Failed to launch uninstall window: $($_.Exception.Message)"
    }
})

$controls.btnSetupSelectAll.Add_Click({
    foreach ($key in $setupItems.Keys) {
        if ($controls[$key]) { $controls[$key].IsChecked = $true }
    }
})

$controls.btnSetupSelectNone.Add_Click({
    foreach ($key in $setupItems.Keys) {
        if ($controls[$key]) { $controls[$key].IsChecked = $false }
    }
})

$controls.btnSetupCheck.Add_Click({ Invoke-SetupAction -Action 'Check' })
$controls.btnSetupInstall.Add_Click({ Invoke-SetupAction -Action 'Install' })
$controls.btnSetupUpdate.Add_Click({ Invoke-SetupAction -Action 'Update' })
$controls.btnSetupUninstall.Add_Click({ Invoke-SetupAction -Action 'Uninstall' })


$controls.btnTestUal.Add_Click({
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtErrors.Text = 'Pick a tenant first.'
        return
    }
    $t = $script:tenantConfigs[$idx]
    if (-not $t.AppId -or -not $t.CertificateThumbprint -or -not $t.PrimaryDomain) {
        $controls.txtErrors.Text = 'Selected tenant is missing AppId / Thumbprint / PrimaryDomain in its config.'
        return
    }

    $controls.txtErrors.Text = ''
    Set-Status "Connecting to Exchange Online for $($t.PrimaryDomain)..."

    Start-AsyncTask `
        -TaskArgs @{
            AppId      = [string]$t.AppId
            Thumbprint = [string]$t.CertificateThumbprint
            Domain     = [string]$t.PrimaryDomain
        } `
        -DisableButtons @('btnTestUal', 'btnUninstall', 'btnRefresh') `
        -Work {
            param($Sync, $TaskArgs)

            # EXO v3 lazy-loads cmdlets on first use; that step writes a progress bar
            # that can block a background runspace. Silence progress so the first
            # cmdlet call (Get-AdminAuditLogConfig) cannot hang on it.
            $ProgressPreference = 'SilentlyContinue'

            try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { $Sync.Log += "Execution policy change failed: $($_.Exception.Message)`r`n" }

            try {
                $Sync.Status = 'Importing ExchangeOnlineManagement...'
                Import-Module ExchangeOnlineManagement -ErrorAction Stop
            }
            catch {
                $Sync.Error = "ExchangeOnlineManagement module not available: $($_.Exception.Message)"
                $Sync.Done = $true
                return
            }

            $connected = $false
            try {
                $Sync.Status = "Connecting to Exchange Online for $($TaskArgs.Domain)..."
                # -CommandName limits cmdlet generation to just what we need, so the
                #   first call doesn't trigger a large auto-module load (the hang point).
                # -DisableWAM avoids the WAM/window-handle path that newer modules
                #   (>=3.9.0) default to, which has no window handle in this runspace.
                Connect-ExchangeOnline -CertificateThumbprint $TaskArgs.Thumbprint -AppId $TaskArgs.AppId -Organization $TaskArgs.Domain -CommandName 'Get-AdminAuditLogConfig' -DisableWAM -ShowBanner:$false -ErrorAction Stop
                $connected = $true
            }
            catch {
                $Sync.Error = "Connect-ExchangeOnline failed: $($_.Exception.Message)"
                $Sync.Done = $true
                return
            }

            try {
                $Sync.Status = 'Querying audit log configuration...'
                $cfg = Get-AdminAuditLogConfig -ErrorAction Stop
                $Sync.Result = @{
                    Domain   = [string]$TaskArgs.Domain
                    Enabled  = [bool]$cfg.UnifiedAuditLogIngestionEnabled
                    OptInRaw = [string]$cfg.UnifiedAuditLogFirstOptInDate
                }
            }
            catch {
                $Sync.Error = "Get-AdminAuditLogConfig failed: $($_.Exception.Message)"
            }
            finally {
                if ($connected) {
                    $Sync.Status = 'Disconnecting...'
                    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop } catch { $Sync.Log += "Exchange disconnect failed: $($_.Exception.Message)`r`n" }
                }
                $Sync.Done = $true
            }
        } `
        -OnProgress {
            param($Sync)
            if ($Sync.Status) { Set-Status $Sync.Status }
        } `
        -OnComplete {
            param($Sync)
            if ($Sync.Log) { $controls.txtWarnings.Text = $Sync.Log }
            if ($Sync.Error) {
                $controls.txtErrors.Text = $Sync.Error
                Set-Status ''
                return
            }
            if (-not $Sync.Result) { Set-Status ''; return }

            $domain  = [string]$Sync.Result.Domain
            $enabled = [bool]$Sync.Result.Enabled
            $statusText = if ($enabled) { 'ENABLED' } else { 'DISABLED' }

            $optInRaw = $Sync.Result.OptInRaw
            $optInDisplay = $null
            if (-not [string]::IsNullOrWhiteSpace([string]$optInRaw)) {
                try {
                    $optInDate = [DateTime]$optInRaw
                    $optInDisplay = $optInDate.ToString('yyyy-MM-dd HH:mm:ss')
                }
                catch {
                    $optInDisplay = [string]$optInRaw
                }
            }

            $msg = if ($enabled) {
                if ($optInDisplay) {
                    "Unified Audit Log is ENABLED for $domain.`r`nFirst opt-in date: $optInDisplay"
                } else {
                    "Unified Audit Log is ENABLED for $domain.`r`nFirst opt-in date: (not recorded)"
                }
            } else {
                $disabledMsg = "Unified Audit Log is DISABLED for $domain."
                if ($optInDisplay) {
                    $disabledMsg += "`r`nPrevious first opt-in date: $optInDisplay"
                }
                $disabledMsg += "`r`n`r`nTo enable, an Exchange admin can run:`r`n  Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled `$true"
                $disabledMsg
            }
            $icon = if ($enabled) { [System.Windows.MessageBoxImage]::Information } else { [System.Windows.MessageBoxImage]::Warning }
            [System.Windows.MessageBox]::Show($msg, 'UAL Status', [System.Windows.MessageBoxButton]::OK, $icon)

            $statusLine = "UAL for ${domain}: $statusText"
            if ($optInDisplay) { $statusLine += " (opt-in: $optInDisplay)" }
            Set-Status $statusLine
        }
})

$controls.btnExit.Add_Click({ $window.Close() })

# Grey/un-grey per-cmdlet option panels as their cmdlet checkboxes change.
# Checked/Unchecked also fire on programmatic changes, so Select Standard /
# Select None need no extra handling.
foreach ($depList in $script:expanderDeps.Values) {
    foreach ($cbName in $depList) {
        if ($controls[$cbName]) {
            $controls[$cbName].Add_Checked({ Update-ExpanderState })
            $controls[$cbName].Add_Unchecked({ Update-ExpanderState })
        }
    }
}

$controls.cbUalAll.Add_Checked({ Update-UalRangeFieldState })
$controls.cbUalAll.Add_Unchecked({ Update-UalRangeFieldState })

$window.Add_Closing({
    if ($script:AsyncJob) {
        $script:AsyncTimer.Stop()
        try { $script:AsyncJob.PowerShell.Stop() } catch { Write-Warning "Background task stop failed: $($_.Exception.Message)" }
        try { $script:AsyncJob.Runspace.Close() } catch { Write-Warning "Background runspace close failed: $($_.Exception.Message)" }
        $script:AsyncJob = $null
    }
})

# ----------------------------------------
# Temp script cleanup
# ----------------------------------------
# Execute / Install / Uninstall write generated .ps1 files to %TEMP% and launch
# them in separate -NoExit windows, so they can't be deleted inline. Sweep
# leftovers from previous runs at startup. The age guard avoids deleting a file
# that a window just launched (or a concurrent GUI instance) may still be reading.
function Remove-StaleTempScript {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Low')]
    param()
    $patterns = @(
        'M365_GUI_Graph_*.ps1',
        'M365_GUI_EXO_*.ps1',
        'M365_App_Install_*.ps1',
        'M365_App_Uninstall_*.ps1'
    )
    $cutoff = (Get-Date).AddMinutes(-10)
    foreach ($pattern in $patterns) {
        Get-ChildItem -Path $env:TEMP -Filter $pattern -File -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt $cutoff } |
            ForEach-Object { if ($PSCmdlet.ShouldProcess($_.FullName, "Remove stale temporary script")) { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue } }
    }
}

# Keep new validation messages visible even when the user collapsed the panel.
foreach ($name in 'txtErrors','txtWarnings') {
    $controls[$name].Add_TextChanged({
        if (-not [string]::IsNullOrWhiteSpace($this.Text)) { $controls.expValidation.IsExpanded = $true }
    })
}

# ----------------------------------------
# Initial state
# ----------------------------------------
Remove-StaleTempScript
$script:tenantConfigs = @()
Update-TenantList
Update-ExpanderState
Update-UalRangeFieldState

[void]$window.ShowDialog()
 -or -not [decimal]::TryParse($Value, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$number) -or $number -lt 0.1) {
        throw 'Interval must be at least 0.1 decimal minutes (use a dot).'
    }
    if ($number -gt 525600) { throw 'Interval must not exceed 525600 minutes.' }
    $number.ToString([Globalization.CultureInfo]::InvariantCulture)
}

function ConvertTo-MegUalResultLimit {
    param([string]$Value)
    $number = [int](ConvertTo-MegPositiveInteger $Value)
    if ($number -gt 5000) { throw 'Result limit must be between 1 and 5000.' }
    [string]$number
}

function Get-MegUalDateTail {
    param($Range)
    if (-not $Range) { return '' }
    $startArg = if ($Range.IsExpr) { $Range.Start } else { Format-MegLiteral $Range.Start }
    $tail = " -StartDate $startArg"
    if ($Range.End) { $tail += " -EndDate $(Format-MegLiteral $Range.End)" }
    $tail
}

function Get-MegUalUtcDay {
    param([datetime]$Day, [switch]$End, [datetime]$Now = [datetime]::UtcNow)
    $utc = [datetime]::SpecifyKind($Day.Date, [DateTimeKind]::Utc)
    if ($End) {
        if ($utc -gt $Now) { throw 'End date cannot be in the future.' }
        $utc = $utc.AddDays(1).AddSeconds(-1)
        if ($utc -gt $Now) { $utc = $Now }
    }
    $utc.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
}

function Get-CmdletOwnFlag {
    param([string]$Cmdlet)

    $sb = New-Object System.Text.StringBuilder

    switch ($Cmdlet) {
        'Get-UAL' {
            $g = $controls.cmbUalClassicGroup.SelectedItem
            if ($g -and $g.Content) { [void]$sb.Append(" -Group $(Format-MegLiteral ($g.Content))") }
            $recordTypes = Split-MultiValue $controls.txtUalClassicRecordType.Text
            if ($recordTypes.Count -gt 0)                 { [void]$sb.Append(" -RecordType $(Format-PsArray $recordTypes)") }
            $operations = Split-MultiValue $controls.txtUalClassicOperation.Text -CommaOnly
            if ($operations.Count -gt 0)                  { [void]$sb.Append(" -Operations $(Format-PsArray $operations)") }
            if ($controls.txtUalClassicIp.Text)           { [void]$sb.Append(" -IPAddresses $(Format-MegLiteral ($controls.txtUalClassicIp.Text))") }
            if ($controls.txtUalClassicObjectIds.Text)    { [void]$sb.Append(" -ObjectIDs $(Format-MegLiteral ($controls.txtUalClassicObjectIds.Text))") }
            if ($controls.txtUalClassicInterval.Text)     { [void]$sb.Append(" -Interval $(ConvertTo-MegPositiveInteger ($controls.txtUalClassicInterval.Text))") }
            if ($controls.txtUalClassicTargetEvents.Text) { [void]$sb.Append(" -TargetEventsPerWindow $(ConvertTo-MegPositiveInteger ($controls.txtUalClassicTargetEvents.Text))") }
            if ($controls.cbUalClassicAuditDataOnly.IsChecked) { [void]$sb.Append(' -AuditDataOnly') }
        }
        'Get-Email' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid)                                    { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
            if ($controls.txtEmailInputFile.Text)         { [void]$sb.Append(" -inputFile $(Format-MegLiteral ($controls.txtEmailInputFile.Text))") }
            if ($controls.cbEmailAttachment.IsChecked)        { [void]$sb.Append(' -Attachment') }
            if ($controls.cbEmailDownloadDuplicates.IsChecked){ [void]$sb.Append(' -DownloadDuplicates') }
        }
        'Get-Attachment' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid) { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
        }
        'Show-Email' {
            $imid = Format-InternetMessageId $controls.txtEmailInternetMessageId.Text
            if ($imid) { [void]$sb.Append(" -InternetMessageId $(Format-MegLiteral $imid)") }
        }
        'Get-Sessions' {
            # Module compares -IP with -eq against ClientIPAddress: single IP only
            $ips = Split-MultiValue $controls.txtMailItemsIp.Text
            if ($ips.Count -gt 0) { [void]$sb.Append(" -IP $(Format-MegLiteral ($ips[0]))") }
        }
        'Get-MessageIDs' {
            $ips = Split-MultiValue $controls.txtMailItemsIp.Text
            if ($ips.Count -gt 0)                    { [void]$sb.Append(" -IP $(Format-MegLiteral ($ips[0]))") }
            if ($controls.txtMailItemsSessions.Text) { [void]$sb.Append(" -Sessions $(Format-MegLiteral ($controls.txtMailItemsSessions.Text))") }
            $d = $controls.cmbMailItemsDownload.SelectedItem
            if ($d -and $d.Content -eq 'Yes') { [void]$sb.Append(' -Download') }
        }
        'Get-GraphEntraSignInLogs' {
            $eventTypes = Split-MultiValue $controls.txtEntraEventTypes.Text
            if ($eventTypes.Count -gt 0) { [void]$sb.Append(" -EventTypes $(Format-PsArray $eventTypes)") }
        }
        'Get-GraphEntraAuditLogs' {
            if ($controls.cbEntraAuditAll.IsChecked) { [void]$sb.Append(' -All') }
        }
        'Get-MFA' {
            if ($controls.cbMfaIncludePhone.IsChecked) { [void]$sb.Append(' -IncludePhoneNumbers') }
        }
        'Get-AllRoleActivity' {
            if ($controls.cbRolesIncludeEmpty.IsChecked) { [void]$sb.Append(' -IncludeEmptyRoles') }
        }
        'Get-SecureScore' {
            $c = $controls.cmbSecScoreCategory.SelectedItem; if ($c -and $c.Content) { [void]$sb.Append(" -Category $(Format-MegLiteral ($c.Content))") }
            $s = $controls.cmbSecScoreService.SelectedItem;  if ($s -and $s.Content) { [void]$sb.Append(" -Service $(Format-MegLiteral ($s.Content))") }
            $f = $controls.cmbSecScoreStatus.SelectedItem;   if ($f -and $f.Content) { [void]$sb.Append(" -StatusFilter $(Format-MegLiteral ($f.Content))") }
        }
        'Get-SecurityAlerts' {
            if ($controls.txtSecAlertId.Text)       { [void]$sb.Append(" -AlertId $(Format-MegLiteral ($controls.txtSecAlertId.Text))") }
            if ($controls.txtSecAlertDaysBack.Text) { [void]$sb.Append(" -DaysBack $(ConvertTo-MegPositiveInteger ($controls.txtSecAlertDaysBack.Text))") }
            if ($controls.txtSecAlertFilter.Text)   { [void]$sb.Append(" -Filter $(Format-MegLiteral ($controls.txtSecAlertFilter.Text))") }
        }
    }

    $sb.ToString()
}

function Test-CmdletPrerequisite {
    param([string]$Cmdlet)

    switch ($Cmdlet) {
        { $_ -in 'Get-Email', 'Get-Attachment', 'Show-Email' } {
            # Match what Get-CmdletOwnFlag will actually emit, not the raw textbox
            $imidSet = [bool](Format-InternetMessageId $controls.txtEmailInternetMessageId.Text)
            if ($Cmdlet -eq 'Get-Email') {
                # -inputFile is a Get-Email-only alternative to -InternetMessageId
                if (-not $imidSet -and -not $controls.txtEmailInputFile.Text.Trim()) { return "$Cmdlet skipped - set -InternetMessageId or -inputFile on the Email Options tab." }
            }
            elseif (-not $imidSet) { return "$Cmdlet skipped - set -InternetMessageId on the Email Options tab." }
            if ((Split-MultiValue $controls.txtGlobalUserId.Text).Count -eq 0) { return "$Cmdlet skipped - the module requires -UserIds; set the Global Options -UserIds field." }
        }
    }
    return $null
}

function Get-UalOptionFlag {
    $sb = New-Object System.Text.StringBuilder

    # [string[]] parameters on Get-UALGraph - must be PS arrays, not comma-joined strings
    $arrayInputs = @(
        @{ Param = 'IpAddress';  Ctl = 'txtUalIp' }
        @{ Param = 'RecordType'; Ctl = 'txtUalRecordType' }
        @{ Param = 'ObjectIDs';  Ctl = 'txtUalObjectId' }
    )
    foreach ($i in $arrayInputs) {
        $vals = Split-MultiValue $controls[$i.Ctl].Text
        if ($vals.Count -gt 0) { [void]$sb.Append(" -$($i.Param) $(Format-PsArray $vals)") }
    }

    # [string] parameters - single value
    $stringInputs = @(
        @{ Param = 'Service';     Ctl = 'txtUalService' }
        @{ Param = 'Keyword';     Ctl = 'txtUalKeyword' }
    )
    foreach ($i in $stringInputs) {
        $val = $controls[$i.Ctl].Text
        if ($val) { [void]$sb.Append(" -$($i.Param) $(Format-MegLiteral $val)") }
    }

    $maxEvents = $controls.txtUalMaxEvents.Text
    if ($controls.cbUalSplitFiles.IsChecked -and $maxEvents) { [void]$sb.Append(" -MaxEventsPerFile $(ConvertTo-MegPositiveInteger $maxEvents)") }

    if ($controls.cbUalSplitFiles.IsChecked) { [void]$sb.Append(' -SplitFiles') }
    if ($controls.cbUalUseV1.IsChecked)      { [void]$sb.Append(' -UseV1') }

    $sb.ToString()
}

# Reporting helpers are embedded verbatim in generated collection scripts.
function Protect-MegReportText {
    param([string]$Text)
    if ($Text -match '(?i)(?:\bauthorization\s*[:=]|\bbearer\s+\S|\b(?:access[_ -]?token|refresh[_ -]?token|id[_ -]?token|client[_ -]?secret|client[_ -]?assertion|password|proof)\s*["'']?\s*[:=]|-----BEGIN (?:[A-Z0-9]+ )*PRIVATE KEY-----|eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+)') { return '[REDACTED]' }
    $Text -replace '[\x00-\x1F\x7F\u0085\u2028\u2029]', ' '
}

function Get-MegReportOutput {
    param([string]$Path)
    $count = 0; [long]$bytes = 0; $complete = $true
    try {
        $pending = New-Object 'System.Collections.Generic.Stack[string]'
        $root = Get-Item -LiteralPath $Path -ErrorAction Stop
        if (-not $root.PSIsContainer -or ($root.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Output root is not an ordinary directory.' }
        $pending.Push($root.FullName)
        while ($pending.Count) {
            foreach ($item in @(Get-ChildItem -LiteralPath $pending.Pop() -Force -ErrorAction Stop)) {
                if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { $complete = $false; continue }
                if ($item.PSIsContainer) { $pending.Push($item.FullName) }
                else { $count++; $bytes += $item.Length }
            }
        }
    } catch { $complete = $false }
    [pscustomobject]@{ FileCount = $count; Bytes = $bytes; EnumerationComplete = $complete }
}

function Write-MegCollectionReport {
    param([string]$Path, [object]$Report)
    $json = $Report | ConvertTo-Json -Depth 12 -ErrorAction Stop
    $encoded = [System.Net.WebUtility]::HtmlEncode($json)
    $html = '<!doctype html><html lang="en"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src ''none''; style-src ''unsafe-inline''"><title>M.E.G. Collection Summary</title><style>body{font:16px Segoe UI,Arial,sans-serif;max-width:1000px;margin:40px auto;padding:20px;color:#233044}pre{white-space:pre-wrap;overflow-wrap:anywhere;background:#f1f4f8;padding:20px;border-radius:8px}h1{color:#183653}</style></head><body><h1>M.E.G. Collection Summary</h1><p>Execution observations only. No evidence completeness or integrity certification.</p><pre>' + $encoded + '</pre></body></html>'
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    foreach ($entry in @(@{Name='Collection_Summary.json';Content=$json},@{Name='Collection_Summary.html';Content=$html})) {
        $file = Join-Path $Path $entry.Name
        $stream = [IO.File]::Open($file,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
        try {
            $writer = New-Object System.IO.StreamWriter($stream,$utf8)
            try { $writer.Write($entry.Content); $writer.Flush() } finally { $writer.Dispose() }
        } finally { $stream.Dispose() }
    }
}

function Add-WrappedCmdlet {
    param(
        [System.Text.StringBuilder]$Sb,
        [string]$Label,
        [string]$Line,
        [System.Text.StringBuilder]$PreviewSb
    )
    $labelEsc = Format-MegLiteral $Label
    $requestEsc = Format-MegLiteral (Protect-MegReportText $Line)
    $reportLabel = Format-MegLiteral (Protect-MegReportText $Label)
    [void]$Sb.AppendLine("if (`$null -eq `$script:megCommandResults) { `$script:megCommandResults = @() }")
    [void]$Sb.AppendLine("# MEG-REPORT-COMMAND")
    [void]$Sb.AppendLine("`$megCommandStart = [datetime]::UtcNow")
    [void]$Sb.AppendLine("`$megCommandStatus = 'CompletedWithoutReportedError'")
    [void]$Sb.AppendLine("try {")
    [void]$Sb.AppendLine("    Write-Host ('[RUN] ' + $reportLabel) -ForegroundColor Cyan")
    [void]$Sb.AppendLine("    $Line")
    [void]$Sb.AppendLine("} catch {")
    [void]$Sb.AppendLine("    `$megCommandStatus = 'Failed'")
    [void]$Sb.AppendLine("    `$script:m365Failures += $labelEsc")
    [void]$Sb.AppendLine("    Write-Host ('[ERROR] ' + $reportLabel + ' : command raised an error; raw diagnostic omitted') -ForegroundColor Red")
    [void]$Sb.AppendLine("} finally {")
    [void]$Sb.AppendLine("    `$megCommandEnd = [datetime]::UtcNow")
    [void]$Sb.AppendLine("    `$script:megCommandResults += [pscustomobject]@{ Command = $reportLabel; Requested = $requestEsc; Status = `$megCommandStatus; StartedUtc = `$megCommandStart.ToString('o'); EndedUtc = `$megCommandEnd.ToString('o'); DurationSeconds = [math]::Round((`$megCommandEnd - `$megCommandStart).TotalSeconds,3); Error = if (`$megCommandStatus -eq 'Failed') { 'Command raised an error; raw diagnostic omitted.' } else { `$null } }")
    [void]$Sb.AppendLine("}")
    [void]$Sb.AppendLine("")

    if ($PreviewSb) {
        [void]$PreviewSb.AppendLine($Line)
        [void]$PreviewSb.AppendLine("")
    }
}

function Get-CommandText {
    $appId      = $controls.txtAppId.Text
    $tenantId   = $controls.txtTenantId.Text
    $thumbprint = $controls.txtThumbprint.Text
    $domain     = $controls.txtDomain.Text
    $userId     = $controls.txtGlobalUserId.Text
    $userList   = Split-MultiValue $userId
    $outputRoot = $controls.txtOutputDir.Text

    $errs = @()
    $warns = @()
    if (-not $appId)      { $errs += 'No App ID - pick a tenant first.' }
    if (-not $tenantId)   { $errs += 'No Tenant ID - pick a tenant first.' }
    if (-not $thumbprint) { $errs += 'No certificate thumbprint - pick a tenant first.' }
    if (-not $domain)     { $errs += 'No primary domain - pick a tenant first.' }
    if (-not $outputRoot) { $errs += 'Output directory is required.' }

    $exoSelected   = Get-SelectedCommand -Map $exoCommands
    $graphSelected = Get-SelectedCommand -Map $graphCommands

    $ualRange = $null
    $startDt  = $controls.dpUalStart.SelectedDate
    $endDt    = $controls.dpUalEnd.SelectedDate
    $daysRaw  = if ($controls.txtUalDaysBack.Text) { $controls.txtUalDaysBack.Text.Trim() } else { '' }
    $pullAll  = [bool]$controls.cbUalAll.IsChecked

    if ($pullAll) {
        $ualRange = [pscustomobject]@{
            Start  = '(Get-Date).ToUniversalTime().AddDays(-365).ToString("yyyy-MM-ddTHH:mm:ssZ")'
            End    = $null
            Label  = 'PullAll365Days'
            IsExpr = $true
        }
    }
    elseif ($startDt -or $endDt) {
        if (-not $startDt) {
            $errs += 'UAL: Start date required when End date is set.'
        }
        else {
            $effectiveEnd = if ($endDt) { $endDt } else { Get-Date }
            if ($effectiveEnd -lt $startDt) {
                $errs += 'UAL: End date must be >= Start date.'
            }
            else {
                $ualRange = [pscustomobject]@{
                    Start  = $startDt.ToString("yyyy-MM-dd")
                    End    = if ($endDt) { $endDt.ToString("yyyy-MM-dd") } else { $null }
                    Label  = "$($startDt.ToString('yyyyMMdd'))-$(if ($endDt) { $endDt.ToString('yyyyMMdd') } else { 'now' })"
                    IsExpr = $false
                }
            }
        }
    }
    elseif ($daysRaw) {
        $n = 0
        if (-not [int]::TryParse($daysRaw, [ref]$n) -or $n -le 0) {
            $errs += "UAL: 'Last N days' must be a positive integer (got '$daysRaw')."
        }
        else {
            $ualRange = [pscustomobject]@{
                Start  = "(Get-Date).ToUniversalTime().AddDays(-$n).ToString(`"yyyy-MM-ddTHH:mm:ssZ`")"
                End    = $null
                Label  = "Last${n}Days"
                IsExpr = $true
            }
        }
    }

    $quickUal = [bool]$controls.cbUALTriage.IsChecked
    if ($quickUal) {
        if (-not $ualRange) { $errs += 'Quick UAL: select a date range or last N days.' }
        if ($controls.txtUalIp.Text.Trim() -or $controls.txtUalService.Text.Trim() -or $controls.txtUalKeyword.Text.Trim() -or $controls.txtUalRecordType.Text.Trim() -or $controls.txtUalObjectId.Text.Trim()) {
            $errs += 'Quick UAL does not support Graph IP, service, keyword, record type or object ID filters. Clear those filters or uncheck Quick UAL.'
        }
        if ($controls.cmbGlobalOutput.SelectedItem.Content -eq 'JSONL') { $errs += 'Quick UAL supports CSV, JSON or SOF-ELK, not JSONL.' }
        $warns += 'Quick UAL is limited to 5000 results per operation; upstream can log errors without throwing. Review logs and use full UAL for exhaustive acquisition.'
    }

    if (-not $exoSelected -and -not $graphSelected -and -not $ualRange) {
        $warns += 'No log collections selected.'
    }

    $mailItemIps = Split-MultiValue $controls.txtMailItemsIp.Text
    if ($mailItemIps.Count -gt 1 -and (@('Get-Sessions','Get-MessageIDs') | Where-Object { $exoSelected -contains $_ })) {
        $warns += "Get-Sessions/Get-MessageIDs -IP accepts a single IP only; using the first ($($mailItemIps[0]))."
    }

    $maxEventsRaw = $controls.txtUalMaxEvents.Text.Trim()
    if ($ualRange -and -not $quickUal -and $controls.cbUalSplitFiles.IsChecked -and $maxEventsRaw) {
        $maxEventsVal = 0
        if (-not [int]::TryParse($maxEventsRaw, [ref]$maxEventsVal) -or $maxEventsVal -le 0) {
            $errs += "UAL: MaxEventsPerFile must be a single positive integer (got '$maxEventsRaw')."
        }
    }

    $numericInputs = @()
    if ($exoSelected -contains 'Get-UAL') {
        $numericInputs += @{ Label = 'UAL Interval'; Value = $controls.txtUalClassicInterval.Text }
        $numericInputs += @{ Label = 'UAL TargetEventsPerWindow'; Value = $controls.txtUalClassicTargetEvents.Text }
    }
    if ($graphSelected -contains 'Get-SecurityAlerts') {
        $numericInputs += @{ Label = 'Security alerts DaysBack'; Value = $controls.txtSecAlertDaysBack.Text }
    }
    foreach ($entry in $numericInputs) {
        if ($entry.Value) {
            try { $null = ConvertTo-MegPositiveInteger $entry.Value }
            catch { $errs += "$($entry.Label): enter a positive integer." }
        }
    }

    $controls.txtErrors.Text = ($errs -join [Environment]::NewLine)
    if ($errs.Count -gt 0) {
        $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
        return $null
    }

    $graphSb        = New-Object System.Text.StringBuilder
    $exoSb          = New-Object System.Text.StringBuilder
    $graphPreviewSb = New-Object System.Text.StringBuilder
    $exoPreviewSb   = New-Object System.Text.StringBuilder

    if ($graphSelected.Count -gt 0 -or ($ualRange -and -not $quickUal)) {
        $connectLine = "Connect-MgGraph -ClientId $(Format-MegLiteral $appId) -TenantId $(Format-MegLiteral $tenantId) -CertificateThumbprint $(Format-MegLiteral $thumbprint) -NoWelcome"
        [void]$graphSb.AppendLine($connectLine)
        [void]$graphSb.AppendLine('')
        [void]$graphPreviewSb.AppendLine($connectLine)
        [void]$graphPreviewSb.AppendLine('')
        foreach ($cmd in $graphSelected) {
            $skip = Test-CmdletPrerequisite -Cmdlet $cmd
            if ($skip) { $warns += $skip; continue }
            $own = Get-CmdletOwnFlag -Cmdlet $cmd
            $caps = $script:cmdletCapabilities[$cmd]
            if ($script:cmdletUserIdsFormat[$cmd] -eq 'Single' -and $caps -contains 'UserIds' -and $userList.Count -gt 1) {
                # Module only accepts one user for this cmdlet - emit one command per user
                $gNoUser = Get-GlobalFlag -Cmdlet $cmd -SkipCaps 'UserIds'
                foreach ($u in $userList) {
                    Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label "$cmd ($u)" -Line "$cmd -UserIds $(Format-MegLiteral $u)$gNoUser$own"
                }
            }
            else {
                $g = Get-GlobalFlag -Cmdlet $cmd
                Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label $cmd -Line "$cmd$g$own"
            }
        }
        if ($ualRange -and -not $quickUal) {
            $globalFlag = Get-GlobalFlag -Cmdlet 'Get-UALGraph'
            $ualFlags = Get-UalOptionFlag
            $customOpsList = Split-MultiValue $controls.txtUalOperations.Text -CommaOnly
            $opsTail = if ($customOpsList.Count -gt 0) { " -Operations $(Format-PsArray $customOpsList)" } else { '' }
            $startArg = if ($ualRange.IsExpr) { $ualRange.Start } else { "$(Format-MegLiteral ($ualRange.Start))" }
            $ualLine  = "Get-UALGraph -SearchName SearchName-UAL-$($ualRange.Label) -StartDate $startArg"
            if ($ualRange.End) { $ualLine += " -EndDate $(Format-MegLiteral ($ualRange.End))" }
            $ualLine += $globalFlag + $ualFlags + $opsTail
            Add-WrappedCmdlet -Sb $graphSb -PreviewSb $graphPreviewSb -Label "Get-UALGraph $($ualRange.Label)" -Line $ualLine
        }
        [void]$graphSb.AppendLine('')
        [void]$graphSb.AppendLine('Disconnect-MgGraph')
        [void]$graphPreviewSb.AppendLine('')
        [void]$graphPreviewSb.AppendLine('Disconnect-MgGraph')
    }

    if ($exoSelected.Count -gt 0 -or ($quickUal -and $ualRange)) {
        $exoConnect = "Connect-ExchangeOnline -CertificateThumbprint $(Format-MegLiteral $thumbprint) -AppId $(Format-MegLiteral $appId) -Organization $(Format-MegLiteral $domain)"
        [void]$exoSb.AppendLine($exoConnect)
        [void]$exoSb.AppendLine('')
        [void]$exoPreviewSb.AppendLine($exoConnect)
        [void]$exoPreviewSb.AppendLine('')
        foreach ($cmd in $exoSelected) {
            $skip = Test-CmdletPrerequisite -Cmdlet $cmd
            if ($skip) { $warns += $skip; continue }
            $own = Get-CmdletOwnFlag -Cmdlet $cmd
            $caps = $script:cmdletCapabilities[$cmd]
            $dateTail = if ($cmd -eq 'Get-MessageTraceLog' -and $userList.Count -gt 0) {
                ' -StartDate (Get-Date).AddDays(-90) -EndDate (Get-Date)'
            } else { '' }
            if ($script:cmdletUserIdsFormat[$cmd] -eq 'Single' -and $caps -contains 'UserIds' -and $userList.Count -gt 1) {
                # Module only accepts one user for this cmdlet - emit one command per user
                $gNoUser = Get-GlobalFlag -Cmdlet $cmd -SkipCaps 'UserIds'
                foreach ($u in $userList) {
                    Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label "$cmd ($u)" -Line "$cmd -UserIds $(Format-MegLiteral $u)$gNoUser$own$dateTail"
                }
            }
            else {
                $g = Get-GlobalFlag -Cmdlet $cmd
                Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label $cmd -Line "$cmd$g$own$dateTail"
            }
        }
        [void]$exoSb.AppendLine('')
        if ($quickUal -and $ualRange) {
            $quickOps = Split-MultiValue $controls.txtUalOperations.Text -CommaOnly
            if ($quickOps.Count -eq 0) { $quickOps = Split-MultiValue $ualOperationsListText -CommaOnly }
            $startArg = if ($ualRange.IsExpr) { $ualRange.Start } else { "$(Format-MegLiteral ($ualRange.Start))" }
            $quickLine = "Get-QuickUALOperations -Operations $(Format-PsArray $quickOps) -StartDate $startArg -MaxResults 5000"
            if ($ualRange.End) { $quickLine += " -EndDate $(Format-MegLiteral ($ualRange.End))" }
            $quickLine += Get-GlobalFlag -Cmdlet 'Get-QuickUALOperations'
            Add-WrappedCmdlet -Sb $exoSb -PreviewSb $exoPreviewSb -Label 'Quick UAL (limited triage; completeness unverified)' -Line $quickLine
        }
        [void]$exoSb.AppendLine('Disconnect-ExchangeOnline -Confirm:$false')
        [void]$exoPreviewSb.AppendLine('')
        [void]$exoPreviewSb.AppendLine('Disconnect-ExchangeOnline -Confirm:$false')
    }

    $previewSb = New-Object System.Text.StringBuilder
    if ($graphPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('# --- Graph window ---')
        [void]$previewSb.Append($graphPreviewSb.ToString())
    }
    if ($graphPreviewSb.Length -gt 0 -and $exoPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('')
    }
    if ($exoPreviewSb.Length -gt 0) {
        [void]$previewSb.AppendLine('# --- EXO window ---')
        [void]$previewSb.Append($exoPreviewSb.ToString())
    }

    $controls.txtWarnings.Text = ($warns -join [Environment]::NewLine)
    [pscustomobject]@{
        Preview = $previewSb.ToString()
        TenantId = $tenantId
        AppId = $appId
        OutputRoot = $outputRoot
        CertificateThumbprint = $thumbprint
        PrimaryDomain = $domain
        Graph   = $graphSb.ToString()
        Exo     = $exoSb.ToString()
    }
}

function Format-StagedCommand {
    param(
        [string]$Body,
        [ValidateSet('Graph','Exo')][string]$Phase = 'Graph',
        [string]$RunStamp,
        [string]$CaseReference = '',
        [string]$Examiner = ''
    )

    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0) { return $Body }
    $tenantDir     = Join-Path $ConfigRoot $script:tenantConfigs[$idx].FolderName
    $tenantDirLit  = Format-MegLiteral $tenantDir
    $outputRootLit = Format-MegLiteral $controls.txtOutputDir.Text
    if (-not $RunStamp) { $RunStamp = Get-Date -Format 'yyyyMMdd_HHmmss' }

    $modules = if ($Phase -eq 'Graph') {
        @('Microsoft.Graph.Authentication','Microsoft-Extractor-Suite')
    } else {
        @('ExchangeOnlineManagement','Microsoft-Extractor-Suite')
    }
    $moduleList = ($modules | ForEach-Object { "'$_'" }) -join ','

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("`$Host.UI.RawUI.WindowTitle = 'M365 GUI - $Phase'")
    [void]$sb.AppendLine("`$ErrorActionPreference = 'Stop'")
    foreach ($helper in 'Get-MegReportOutput','Write-MegCollectionReport','Protect-MegReportText') {
        [void]$sb.AppendLine("function $helper {")
        [void]$sb.AppendLine((Get-Command $helper -CommandType Function).Definition)
        [void]$sb.AppendLine('}')
    }
    [void]$sb.AppendLine("`$megPhaseStart = [datetime]::UtcNow")
    [void]$sb.AppendLine("`$script:megCommandResults = @()")
    $plannedCount = [regex]::Matches($Body, '(?m)^# MEG-REPORT-COMMAND\r?$').Count
    [void]$sb.AppendLine("try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { Write-Warning `"Execution policy change failed: `$(`$_.Exception.Message)`" }")
    [void]$sb.AppendLine("if (`$PSVersionTable.PSEdition -eq 'Core') {")
    [void]$sb.AppendLine("    # Make Windows PowerShell CurrentUser modules visible when running under pwsh")
    [void]$sb.AppendLine("    `$winPsUserModules = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WindowsPowerShell\Modules'")
    [void]$sb.AppendLine("    if ((Test-Path `$winPsUserModules) -and `$env:PSModulePath -notlike `"*`$winPsUserModules*`") { `$env:PSModulePath += ';' + `$winPsUserModules }")
    [void]$sb.AppendLine("}")
    [void]$sb.AppendLine("`$runStamp   = $(Format-MegLiteral $RunStamp)")
    [void]$sb.AppendLine("`$tenantDir  = $tenantDirLit")
    [void]$sb.AppendLine("`$outputRoot = $outputRootLit")
    [void]$sb.AppendLine("`$stagingDir = Join-Path `$tenantDir ('_staging\' + `$runStamp + '_$Phase')")
    [void]$sb.AppendLine("`$finalDir   = Join-Path `$outputRoot (`$runStamp + '\$Phase')")
    [void]$sb.AppendLine("if (Test-Path -LiteralPath `$stagingDir -ErrorAction Stop) { throw `"Staging directory already exists: `$stagingDir`" }")
    [void]$sb.AppendLine("New-Item -ItemType Directory -Path `$stagingDir -ErrorAction Stop | Out-Null")
    [void]$sb.AppendLine("New-Item -ItemType Directory -Path `$finalDir   -Force | Out-Null")
    [void]$sb.AppendLine("`$script:m365Failures = @()")
    [void]$sb.AppendLine("try {")
    [void]$sb.AppendLine("foreach (`$m in $moduleList) {")
    [void]$sb.AppendLine("    try { Import-Module `$m -ErrorAction Stop } catch { Write-Host `"[ERROR] Could not import `$m; raw diagnostic omitted.`" -ForegroundColor Red; throw }")
    [void]$sb.AppendLine("}")
    [void]$sb.AppendLine("Set-Location -LiteralPath `$stagingDir -ErrorAction Stop")
    [void]$sb.Append($Body)
    [void]$sb.AppendLine("} catch {")
    [void]$sb.AppendLine("    `$script:m365Failures += 'Phase initialization or cleanup'")
    [void]$sb.AppendLine("    Write-Host '[ERROR] Phase failed; raw diagnostic omitted.' -ForegroundColor Red")
    [void]$sb.AppendLine("} finally {")
    [void]$sb.AppendLine("    try {")
    [void]$sb.AppendLine("    Set-Location -LiteralPath `$tenantDir -ErrorAction Stop")
    [void]$sb.AppendLine("    foreach (`$item in @(Get-ChildItem -LiteralPath `$stagingDir -Force -ErrorAction Stop)) {")
    [void]$sb.AppendLine("        `$destination = Join-Path `$finalDir `$item.Name")
    [void]$sb.AppendLine("        if (Test-Path -LiteralPath `$destination -ErrorAction Stop) { throw `"Evidence destination already exists: `$destination`" }")
    [void]$sb.AppendLine("        Move-Item -LiteralPath `$item.FullName -Destination `$destination -ErrorAction Stop")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    if (Get-ChildItem -LiteralPath `$stagingDir -Force -ErrorAction Stop) {")
    [void]$sb.AppendLine("        Write-Host `"[WARN] Some files could not be moved and remain in: `$stagingDir`" -ForegroundColor Yellow")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Evidence transfer incomplete'")
    [void]$sb.AppendLine("    } else {")
    [void]$sb.AppendLine("        [System.IO.Directory]::Delete(`$stagingDir, `$false)")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    } catch {")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Evidence transfer failed'")
    [void]$sb.AppendLine("        Write-Host `"[ERROR] Evidence transfer failed; inspect staging directory `$stagingDir. Raw diagnostic omitted.`" -ForegroundColor Red")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    try {")
    [void]$sb.AppendLine("        `$megOutput = Get-MegReportOutput -Path `$finalDir")
    [void]$sb.AppendLine("        if (-not `$megOutput.EnumerationComplete) { `$script:m365Failures += 'Output enumeration incomplete' }")
    [void]$sb.AppendLine("        if (`$script:megCommandResults.Count -lt $plannedCount) { `$script:m365Failures += 'Not all planned commands attempted' }")
    [void]$sb.AppendLine("        `$megEnd = [datetime]::UtcNow")
    [void]$sb.AppendLine("        `$megReport = [ordered]@{ SchemaVersion = 1; ToolVersion = '$script:MegVersion'; CollectionId = `$runStamp; Phase = '$Phase'; CaseReference = $(Format-MegLiteral (Protect-MegReportText $CaseReference)); Examiner = $(Format-MegLiteral (Protect-MegReportText $Examiner)); ConfiguredTenantId = $(Format-MegLiteral ([string]$controls.txtTenantId.Text)); ConfiguredAppId = $(Format-MegLiteral ([string]$controls.txtAppId.Text)); StartedUtc = `$megPhaseStart.ToString('o'); EndedUtc = `$megEnd.ToString('o'); DurationSeconds = [math]::Round((`$megEnd - `$megPhaseStart).TotalSeconds,3); Runtime = `$PSVersionTable.PSVersion.ToString(); Modules = @(Get-Module | ForEach-Object { [pscustomobject]@{ Name = `$_.Name; Version = `$_.Version.ToString() } }); PlannedCommandCount = $plannedCount; NotAttemptedCount = [math]::Max(0, $plannedCount - `$script:megCommandResults.Count); Commands = @(`$script:megCommandResults); Failures = @(`$script:m365Failures | ForEach-Object { Protect-MegReportText `$_ }); Output = `$megOutput; StagingRemains = (Test-Path -LiteralPath `$stagingDir); Status = if (`$script:m365Failures.Count -or -not `$megOutput.EnumerationComplete -or `$script:megCommandResults.Count -lt $plannedCount) { 'IncompleteOrErrors' } else { 'NoReportedErrors' }; Completeness = 'Not independently verified'; Integrity = 'Not assessed' }")
    [void]$sb.AppendLine("        Write-MegCollectionReport -Path `$finalDir -Report `$megReport")
    [void]$sb.AppendLine("    } catch {")
    [void]$sb.AppendLine("        `$script:m365Failures += 'Collection report generation failed'")
    [void]$sb.AppendLine("        Write-Warning 'Collection report could not be fully written; existing files were not overwritten.'")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("    Write-Host `"$Phase output destination: `$finalDir`"")
    [void]$sb.AppendLine("    if (`$script:m365Failures.Count -gt 0) {")
    [void]$sb.AppendLine("        Write-Host ''")
    [void]$sb.AppendLine("        Write-Host `"[SUMMARY] `$(`$script:m365Failures.Count) failure(s) recorded in $Phase phase:`" -ForegroundColor Yellow")
    [void]$sb.AppendLine("        `$script:m365Failures | ForEach-Object { Write-Host ('  - ' + (Protect-MegReportText `$_)) -ForegroundColor Yellow }")
    [void]$sb.AppendLine("        throw 'Collection phase incomplete; review errors and retained staging files.'")
    [void]$sb.AppendLine("    } else {")
    [void]$sb.AppendLine("        Write-Host `"[SUMMARY] All $Phase cmdlets completed without reported errors; validate collection completeness separately.`" -ForegroundColor Green")
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("}")
    $sb.ToString()
}

# ----------------------------------------
# Module management helpers (M.E.G Setup tab)
# Pure PowerShellGet logic - no $controls/WPF. Injected into the setup worker
# runspace by name; keep param() inside the body (rehydration/tests rely on it).
# ----------------------------------------
function Get-GraphSubmoduleName {
    param([Parameter(Mandatory)][ValidateSet('Graph','Beta')][string]$Family)

    $all = @(Get-InstalledModule -Name 'Microsoft.Graph.*' -ErrorAction SilentlyContinue)
    $names = switch ($Family) {
        'Graph' { $all | Where-Object { $_.Name -notlike 'Microsoft.Graph.Beta*' } }
        'Beta'  { $all | Where-Object { $_.Name -like 'Microsoft.Graph.Beta.*' } }
    }
    # Authentication last: every other submodule depends on it, so it must be
    # uninstalled after them
    ,@($names | Select-Object -ExpandProperty Name -Unique | Sort-Object |
        Sort-Object { if ($_ -eq 'Microsoft.Graph.Authentication') { 1 } else { 0 } })
}

function Get-ModuleUpdateStatus {
    param([Parameter(Mandatory)][string]$Name)

    # PowerShellGet Version values can be strings with prerelease suffixes;
    # strip the suffix and cast defensively
    $toVersion = {
        param($v)
        $base = ("$v" -split '-')[0]
        $out = $null
        if ([version]::TryParse($base, [ref]$out)) { $out } else { $null }
    }

    $installed = @(Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue |
        Sort-Object { & $toVersion $_.Version } -Descending)
    $highest = if ($installed.Count -gt 0) { $installed[0] } else { $null }

    $scope = $null
    if ($installed.Count -gt 0) {
        $scopes = @($installed | ForEach-Object {
            if ("$($_.InstalledLocation)" -like "$env:ProgramFiles*") { 'AllUsers' } else { 'CurrentUser' }
        } | Select-Object -Unique)
        if ($scopes.Count -gt 1) { $scope = 'Mixed' } else { $scope = $scopes[0] }
    }

    $found = $null
    try { $found = Find-Module -Name $Name -Repository PSGallery -ErrorAction Stop }
    catch { $found = $null }

    $latestV  = if ($found)   { & $toVersion $found.Version }   else { $null }
    $highestV = if ($highest) { & $toVersion $highest.Version } else { $null }

    $status =
        if ($installed.Count -eq 0) { 'NotInstalled' }
        elseif (-not $found)        { 'GalleryUnreachable' }
        elseif ($latestV -and $highestV) {
            if ($latestV -gt $highestV) { 'UpdateAvailable' } else { 'Current' }
        }
        else {
            # Unparseable version on either side: fall back to string equality
            if ("$($found.Version)" -eq "$($highest.Version)") { 'Current' } else { 'UpdateAvailable' }
        }

    @{
        Name              = $Name
        InstalledVersions = @($installed | ForEach-Object { "$($_.Version)" })
        HighestInstalled  = if ($highest) { "$($highest.Version)" } else { $null }
        Scope             = $scope
        Latest            = if ($found) { "$($found.Version)" } else { $null }
        Status            = $status
        StaleCount        = [Math]::Max(0, $installed.Count - 1)
    }
}

function Remove-OldModuleVersion {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$KeepVersion,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $removed = 0
    $warned  = 0
    $all = @()
    try { $all = @(Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue) }
    catch {
        [void]$Log.AppendLine("[WARN] $Name : could not enumerate installed versions - $($_.Exception.Message)")
        $warned++
    }
    foreach ($m in $all) {
        if ("$($m.Version)" -eq $KeepVersion) { continue }
        if (-not $PSCmdlet.ShouldProcess("$Name $($m.Version)", "Remove superseded module version")) { continue }
        try {
            Uninstall-Module -Name $Name -RequiredVersion "$($m.Version)" -Force -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $Name $($m.Version) removed (superseded by $KeepVersion).")
            $removed++
        }
        catch {
            [void]$Log.AppendLine("[WARN] $Name $($m.Version) could not be removed - $($_.Exception.Message) If this is the Program Files copy, remove it from an elevated session.")
            $warned++
        }
    }
    @{ Removed = $removed; Warned = $warned }
}

function Invoke-ModuleUpdate {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $status = Get-ModuleUpdateStatus -Name $Name

    switch ($status.Status) {
        'NotInstalled' {
            [void]$Log.AppendLine("[SKIP] $Name not installed - use Install Selected first.")
            return
        }
        'GalleryUnreachable' {
            [void]$Log.AppendLine("[WARN] $Name : could not query PSGallery for the latest version.")
            return
        }
        'UpdateAvailable' {
            [void]$Log.AppendLine("[RUN]  Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber  ($($status.HighestInstalled) -> $($status.Latest))")
            Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $Name updated $($status.HighestInstalled) -> $($status.Latest).")
            if ($status.Scope -in @('AllUsers','Mixed')) {
                [void]$Log.AppendLine("[WARN] $Name $($status.HighestInstalled) also exists in Program Files (AllUsers); the new CurrentUser $($status.Latest) takes precedence. Remove the old copy from an elevated session.")
            }
            [void](Remove-OldModuleVersion -Name $Name -KeepVersion $status.Latest -Log $Log)
        }
        'Current' {
            [void]$Log.AppendLine("[SKIP] $Name already current at $($status.HighestInstalled).")
            if ($status.StaleCount -gt 0) {
                [void]$Log.AppendLine("[RUN]  Removing $($status.StaleCount) stale version(s) of $Name.")
                [void](Remove-OldModuleVersion -Name $Name -KeepVersion $status.HighestInstalled -Log $Log)
            }
        }
    }

    # Graph meta-modules: also sweep stale versions of every installed submodule
    $family = $null
    if ($Name -eq 'Microsoft.Graph') { $family = 'Graph' }
    elseif ($Name -eq 'Microsoft.Graph.Beta') { $family = 'Beta' }
    if ($family) {
        foreach ($sub in (Get-GraphSubmoduleName -Family $family)) {
            $subAll = @(Get-InstalledModule -Name $sub -AllVersions -ErrorAction SilentlyContinue |
                Sort-Object { [version](("$($_.Version)" -split '-')[0]) } -Descending)
            if ($subAll.Count -gt 1) {
                [void](Remove-OldModuleVersion -Name $sub -KeepVersion "$($subAll[0].Version)" -Log $Log)
            }
        }
    }
}

function Invoke-ModuleUninstall {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][System.Text.StringBuilder]$Log
    )

    $family = $null
    if ($Name -eq 'Microsoft.Graph') { $family = 'Graph' }
    elseif ($Name -eq 'Microsoft.Graph.Beta') { $family = 'Beta' }

    # Meta-modules first (submodules are their dependencies), Authentication
    # last (everything depends on it) - Get-GraphSubmoduleName orders it last
    $targets = @($Name)
    if ($family) {
        $subs = Get-GraphSubmoduleName -Family $family
        if ($family -eq 'Graph') {
            $betaRemains = @(Get-InstalledModule -Name 'Microsoft.Graph.Beta*' -ErrorAction SilentlyContinue).Count -gt 0
            if ($betaRemains -and ($subs -contains 'Microsoft.Graph.Authentication')) {
                $subs = @($subs | Where-Object { $_ -ne 'Microsoft.Graph.Authentication' })
                [void]$Log.AppendLine("[INFO] Keeping Microsoft.Graph.Authentication - installed Microsoft.Graph.Beta modules depend on it.")
            }
        }
        elseif ($family -eq 'Beta') {
            # If no non-Beta Graph module remains, Authentication would be orphaned
            $graphRemains = @(Get-InstalledModule -Name 'Microsoft.Graph' -ErrorAction SilentlyContinue).Count -gt 0 -or
                            @(Get-GraphSubmoduleName -Family 'Graph' | Where-Object { $_ -ne 'Microsoft.Graph.Authentication' }).Count -gt 0
            if (-not $graphRemains -and @(Get-InstalledModule -Name 'Microsoft.Graph.Authentication' -ErrorAction SilentlyContinue).Count -gt 0) {
                $subs = @($subs) + @('Microsoft.Graph.Authentication')
            }
        }
        [void]$Log.AppendLine("[INFO] $Name is a meta-module - also removing $(@($subs).Count) submodule(s).")
        $targets = @($targets) + @($subs)
    }

    foreach ($t in $targets) {
        if (-not (Get-InstalledModule -Name $t -ErrorAction SilentlyContinue)) {
            [void]$Log.AppendLine("[SKIP] $t not installed.")
            continue
        }
        if (-not $PSCmdlet.ShouldProcess($t, "Uninstall all module versions")) { continue }
        try {
            Uninstall-Module -Name $t -AllVersions -Force -ErrorAction Stop
            [void]$Log.AppendLine("[OK]   $t uninstalled.")
        }
        catch {
            # One stuck version must not keep the rest installed - retry per version
            $failedCount = 0
            foreach ($v in @(Get-InstalledModule -Name $t -AllVersions -ErrorAction SilentlyContinue)) {
                try { Uninstall-Module -Name $t -RequiredVersion "$($v.Version)" -Force -ErrorAction Stop }
                catch {
                    $failedCount++
                    [void]$Log.AppendLine("[WARN] $t $($v.Version) could not be removed - $($_.Exception.Message) If this is the Program Files copy, remove it from an elevated session.")
                }
            }
            if ($failedCount -eq 0) { [void]$Log.AppendLine("[OK]   $t uninstalled (per-version).") }
        }
    }
}

function ConvertTo-MegModuleStatusRow {
    param([hashtable]$Status)
    [pscustomobject]@{
        Name = [string]$Status.Name
        Installed = if ($Status.HighestInstalled) { [string]$Status.HighestInstalled } else { 'Not detected' }
        Scope = if ($Status.Scope) { [string]$Status.Scope } else { '-' }
        Latest = if ($Status.Latest) { [string]$Status.Latest } else { 'Unknown' }
        Status = switch ($Status.Status) {
            'Current' { 'Current' }
            'UpdateAvailable' { 'Update available' }
            'NotInstalled' { 'Not detected' }
            'GalleryUnreachable' { 'Gallery unreachable' }
            default { 'Unverified' }
        }
    }
}

function Invoke-SetupAction {
    param([ValidateSet('Install','Update','Uninstall','Check')][string]$Action)

    $selected = @()
    if ($Action -eq 'Check') {
        # Check is read-only and surveys everything, regardless of checkboxes
        foreach ($v in $setupItems.Values) { $selected += $v }
    }
    else {
        foreach ($key in $setupItems.Keys) {
            if ($controls[$key] -and $controls[$key].IsChecked) {
                $selected += $setupItems[$key]
            }
        }
        if ($selected.Count -eq 0) {
            $controls.txtErrors.Text = 'Nothing selected — tick one or more items in the M.E.G Setup tab.'
            return
        }
    }
    $controls.txtErrors.Text = ''

    if ($Action -ne 'Check') {
        $confirmText = "Run $Action for $($selected.Count) item(s) in this session (CurrentUser scope)?"
        if ($Action -eq 'Update') {
            $confirmText += " Older side-by-side versions are removed after a successful update."
        }
        if ($Action -eq 'Uninstall' -and @($selected | Where-Object { $_.Name -in 'Microsoft.Graph','Microsoft.Graph.Beta' }).Count -gt 0) {
            $confirmText += " Graph meta-modules are removed together with their Microsoft.Graph.* submodules."
        }
        $confirm = [System.Windows.MessageBox]::Show(
            $confirmText,
            "M.E.G Setup - $Action",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Question)
        if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }
    }

    # Flatten selection to plain data for the worker runspace
    $items = @(foreach ($i in $selected) { @{ Name = [string]$i.Name; Type = [string]$i.Type } })

    # The worker runspace does not inherit script functions - ship definitions
    $helpers = @{}
    foreach ($h in @('Get-GraphSubmoduleName','Get-ModuleUpdateStatus','Remove-OldModuleVersion','Invoke-ModuleUpdate','Invoke-ModuleUninstall','ConvertTo-MegModuleStatusRow')) {
        $helpers[$h] = (Get-Command $h -CommandType Function).Definition
    }

    $controls.gridSetupStatus.ItemsSource = $null
    $controls.txtSetupCommands.Text = "# M.E.G Setup - $Action starting..."
    Set-Status "M.E.G Setup: $Action running..."

    Start-AsyncTask `
        -TaskArgs @{ Action = $Action; Items = $items; Helpers = $helpers } `
        -DisableButtons @('btnSetupCheck','btnSetupInstall','btnSetupUpdate','btnSetupUninstall') `
        -Work {
            param($Sync, $TaskArgs)

            $Action = $TaskArgs.Action
            foreach ($kv in $TaskArgs.Helpers.GetEnumerator()) {
                Set-Item -Path "function:$($kv.Key)" -Value ([scriptblock]::Create($kv.Value))
            }
            $log = New-Object System.Text.StringBuilder
            [void]$log.AppendLine("# M.E.G Setup - $Action (CurrentUser scope)")
            [void]$log.AppendLine('')
            if ($Action -eq 'Check') {
                [void]$log.AppendLine("[INFO] GUI PowerShell: $($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)")
                $userModDir = if ($PSVersionTable.PSEdition -eq 'Core') { 'PowerShell\Modules' } else { 'WindowsPowerShell\Modules' }
                [void]$log.AppendLine("[INFO] CurrentUser installs target: $(Join-Path ([Environment]::GetFolderPath('MyDocuments')) $userModDir)")
                if ($PSVersionTable.PSEdition -eq 'Core') {
                    [void]$log.AppendLine("[WARN] M.E.G is running under PowerShell 7 - Setup installs land in Documents\PowerShell\Modules, which the Windows PowerShell 5.1 EXO window cannot see.")
                }
                [void]$log.AppendLine('')
            }
            $Sync.Log = $log.ToString()

            $hasPsItem = $TaskArgs.Items | Where-Object { $_.Type -eq 'Module' -or $_.Type -eq 'Script' }
            if ($hasPsItem -and $Action -ne 'Check') {
                try {
                    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop
                    [void]$log.AppendLine('[INFO] Process execution policy set to Bypass.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] Could not set execution policy: $($_.Exception.Message)")
                }
            }
            if ($hasPsItem) {
                try {
                    Import-Module PackageManagement -ErrorAction Stop
                    Import-Module PowerShellGet     -ErrorAction Stop
                    [void]$log.AppendLine('[INFO] PackageManagement and PowerShellGet imported.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] Could not import PowerShellGet: $($_.Exception.Message)")
                }
            }
            if ($Action -eq 'Install' -and $hasPsItem) {
                try {
                    if (-not (Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue)) {
                        Register-PSRepository -Default
                    }
                    Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction SilentlyContinue
                    [void]$log.AppendLine('[INFO] PSGallery registered and trusted.')
                }
                catch {
                    [void]$log.AppendLine("[WARN] PSGallery setup: $($_.Exception.Message)")
                }
            }
            $Sync.Log = $log.ToString()

            $statusRows = @()
            foreach ($item in $TaskArgs.Items) {
                $name = $item.Name
                $Sync.Status = "M.E.G Setup: $Action $name..."
                try {
                    switch ($item.Type) {
                        'Module' {
                            switch ($Action) {
                                'Install' {
                                    [void]$log.AppendLine("[RUN]  Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber")
                                    $Sync.Log = $log.ToString()
                                    Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name installed.")
                                    # Repeated installs must not accumulate versions
                                    $postStatus = Get-ModuleUpdateStatus -Name $name
                                    if ($postStatus.HighestInstalled) {
                                        [void](Remove-OldModuleVersion -Name $name -KeepVersion $postStatus.HighestInstalled -Log $log)
                                    }
                                }
                                'Update'    { Invoke-ModuleUpdate -Name $name -Log $log }
                                'Uninstall' { Invoke-ModuleUninstall -Name $name -Log $log }
                                'Check' {
                                    $s = Get-ModuleUpdateStatus -Name $name
                                    $statusRows += ConvertTo-MegModuleStatusRow -Status $s
                                    $installedDesc = 'not installed'
                                    if ($s.Status -ne 'NotInstalled') {
                                        $installedDesc = "installed $($s.HighestInstalled) ($($s.Scope))"
                                        if ($s.StaleCount -gt 0) { $installedDesc += " +$($s.StaleCount) stale" }
                                    }
                                    $latestDesc = 'latest ?'
                                    if ($s.Latest) { $latestDesc = "latest $($s.Latest)" }
                                    $verdict = switch ($s.Status) {
                                        'Current'            { 'current' }
                                        'UpdateAvailable'    { "UPDATE AVAILABLE $($s.HighestInstalled) -> $($s.Latest)" }
                                        'NotInstalled'       { '-' }
                                        'GalleryUnreachable' { 'gallery unreachable' }
                                    }
                                    [void]$log.AppendLine(("{0,-28} {1,-38} {2,-16} {3}" -f $name, $installedDesc, $latestDesc, $verdict))
                                    if ($name -in 'Microsoft.Graph','Microsoft.Graph.Beta') {
                                        $fam = 'Graph'
                                        if ($name -eq 'Microsoft.Graph.Beta') { $fam = 'Beta' }
                                        $subs = Get-GraphSubmoduleName -Family $fam
                                        if ($subs.Count -gt 0) {
                                            $staleSubs = 0
                                            foreach ($sub in $subs) {
                                                $staleSubs += [Math]::Max(0, @(Get-InstalledModule -Name $sub -AllVersions -ErrorAction SilentlyContinue).Count - 1)
                                            }
                                            [void]$log.AppendLine(("{0,-28} {1} submodule(s) installed, {2} stale submodule version(s)" -f '', $subs.Count, $staleSubs))
                                        }
                                    }
                                }
                            }
                        }
                        'Script' {
                            switch ($Action) {
                                'Install' {
                                    [void]$log.AppendLine("[RUN]  Install-Script -Name $name -Scope CurrentUser -Force")
                                    $Sync.Log = $log.ToString()
                                    Install-Script -Name $name -Scope CurrentUser -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script installed.")
                                }
                                'Update' {
                                    [void]$log.AppendLine("[RUN]  Install-Script -Name $name -Scope CurrentUser -Force")
                                    $Sync.Log = $log.ToString()
                                    Install-Script -Name $name -Scope CurrentUser -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script updated.")
                                }
                                'Uninstall' {
                                    [void]$log.AppendLine("[RUN]  Uninstall-Script -Name $name -Force")
                                    $Sync.Log = $log.ToString()
                                    Uninstall-Script -Name $name -Force -ErrorAction Stop
                                    [void]$log.AppendLine("[OK]   $name script uninstalled.")
                                }
                            }
                        }
                        'Git' {
                            $wingetArgs = switch ($Action) {
                                'Install'   { @('install', $name, '--silent', '--accept-package-agreements', '--accept-source-agreements') }
                                'Update'    { @('upgrade', $name, '--silent', '--accept-package-agreements', '--accept-source-agreements') }
                                'Uninstall' { @('uninstall', $name, '--silent') }
                            }
                            [void]$log.AppendLine("[RUN]  winget $($wingetArgs -join ' ')")
                            $Sync.Log = $log.ToString()
                            $wingetOut = & winget @wingetArgs 2>&1 | Out-String
                            if ($wingetOut.Trim()) { [void]$log.AppendLine($wingetOut.TrimEnd()) }
                            if ($LASTEXITCODE -ne 0) { throw "winget exited with code $LASTEXITCODE" }
                            [void]$log.AppendLine("[OK]   $name ($Action via winget) complete.")
                        }
                    }
                }
                catch {
                    [void]$log.AppendLine("[FAIL] $name : $($_.Exception.Message)")
                    if ($Action -eq 'Check' -and -not @($statusRows | Where-Object { $_.Name -eq $name }).Count) {
                        $statusRows += [pscustomobject]@{ Name = $name; Installed = 'Unknown'; Scope = 'Unknown'; Latest = 'Unknown'; Status = 'Check failed' }
                    }
                }
                $Sync.Log = $log.ToString()
            }

            [void]$log.AppendLine('')
            [void]$log.AppendLine('# Done.')
            $Sync.Log = $log.ToString()
            $Sync.Result = @{ Action = $Action; Rows = @($statusRows) }
            $Sync.Done = $true
        } `
        -OnProgress {
            param($Sync)
            if ($Sync.Status) { Set-Status $Sync.Status }
            if ($Sync.Log -and $controls.txtSetupCommands.Text -ne $Sync.Log) {
                $controls.txtSetupCommands.Text = $Sync.Log
                $controls.txtSetupCommands.ScrollToEnd()
            }
        } `
        -OnComplete {
            param($Sync)
            if ($Sync.Log) {
                $controls.txtSetupCommands.Text = $Sync.Log
                $controls.txtSetupCommands.ScrollToEnd()
            }
            if ($Sync.Error) {
                $controls.txtErrors.Text = "Setup task error: $($Sync.Error)"
                Set-Status ''
            }
            else {
                if ($Sync.Result -and $Sync.Result.Action -eq 'Check') { $controls.gridSetupStatus.ItemsSource = @($Sync.Result.Rows) }
                $actionLabel = if ($Sync.Result -and $Sync.Result.Action) { $Sync.Result.Action } else { 'action' }
                Set-Status "M.E.G Setup: $actionLabel complete."
            }
        }
}

# ----------------------------------------
# Background task plumbing (one task at a time)
# ----------------------------------------
# Pattern: the worker runspace writes plain values (strings/bools/hashtables of
# strings) into a synchronized hashtable; a DispatcherTimer on the UI thread
# polls it. Worker scriptblocks must only reference $Sync and $TaskArgs -
# $controls/$window/$script: variables do not exist in the worker runspace.
$script:AsyncJob   = $null
$script:AsyncTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:AsyncTimer.Interval = [TimeSpan]::FromMilliseconds(250)

function Start-AsyncTask {
    param(
        [Parameter(Mandatory)][scriptblock]$Work,   # param($Sync,$TaskArgs) - runs in background runspace
        [hashtable]$TaskArgs = @{},                 # plain data only
        [string[]]$DisableButtons = @(),
        [scriptblock]$OnProgress = $null,           # param($Sync) - UI thread, every tick
        [scriptblock]$OnComplete = $null            # param($Sync) - UI thread, once
    )

    if ($script:AsyncJob) {
        $controls.txtErrors.Text = 'Another background task is still running.'
        return
    }

    $sync = [hashtable]::Synchronized(@{
        Status = ''      # short transient text for the status bar
        Log    = ''      # full log text (setup actions)
        Done   = $false
        Result = $null   # plain hashtable describing the outcome
        Error  = $null   # terminal error message string
    })

    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.ThreadOptions  = 'ReuseThread'
    $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($Work).AddArgument($sync).AddArgument($TaskArgs)

    foreach ($name in $DisableButtons) {
        if ($controls[$name]) { $controls[$name].IsEnabled = $false }
    }

    $script:AsyncJob = @{
        PowerShell = $ps
        Runspace   = $rs
        Handle     = $ps.BeginInvoke()
        Sync       = $sync
        OnProgress = $OnProgress
        OnComplete = $OnComplete
        Buttons    = $DisableButtons
    }
    $script:AsyncTimer.Start()
}

$script:AsyncTimer.Add_Tick({
    $job = $script:AsyncJob
    if (-not $job) { $script:AsyncTimer.Stop(); return }
    $sync = $job.Sync

    if ($job.OnProgress) { & $job.OnProgress $sync }

    if ($sync.Done -or $job.Handle.IsCompleted) {
        $script:AsyncTimer.Stop()
        $script:AsyncJob = $null
        try { [void]$job.PowerShell.EndInvoke($job.Handle) }
        catch { if (-not $sync.Error) { $sync.Error = $_.Exception.Message } }
        $job.PowerShell.Dispose()
        $job.Runspace.Close()
        $job.Runspace.Dispose()

        foreach ($name in $job.Buttons) {
            if ($controls[$name]) { $controls[$name].IsEnabled = $true }
        }
        Update-TenantButtonState
        if ($job.OnComplete) { & $job.OnComplete $sync }
    }
})

# ----------------------------------------
# Event wiring
# ----------------------------------------
$controls.btnHealthCheck.Add_Click({
    if ($script:AsyncJob) { return }
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) { return }
    $config = $script:tenantConfigs[$idx]
    $output = [string]$controls.txtOutputDir.Text
    $cloud = [bool]$controls.cbHealthCloud.IsChecked
    $healthDefs = @{}
    foreach ($name in 'ConvertTo-MegHealthRow','Get-MegHealthSummary','Test-MegHealthIdentity','Get-MegCertificateHealth','Get-MegOutputHealth','Get-MegPermissionHealth') {
        $healthDefs[$name] = (Get-Command $name -CommandType Function).Definition
    }
    $permissionData = $null
    try { $permissionData = Get-MegHealthReadbackDefinition -InstallerText $installerScriptText }
    catch { Write-Verbose 'Permission read-back definitions unavailable.' }
    $controls.gridHealthResults.ItemsSource = $null
    $controls.txtHealthSummary.Text = 'Checking selected tenant...'
    $argsHealth = @{
        Config = $config; Output = $output; Cloud = $cloud; Definitions = $healthDefs; PermissionData = $permissionData
        GraphSelected = [bool](@(Get-SelectedCommand -Map $graphCommands).Count)
        ExoSelected = [bool](@(Get-SelectedCommand -Map $exoCommands).Count -or $controls.cbUALTriage.IsChecked)
        UalGraph = [bool](-not $controls.cbUALTriage.IsChecked -and ($controls.cbUalAll.IsChecked -or $controls.dpUalStart.SelectedDate -or $controls.dpUalEnd.SelectedDate -or $controls.txtUalDaysBack.Text.Trim()))
    }
    # Prevent tenant selection and competing authentication/setup while the worker is active.
    Start-AsyncTask -TaskArgs $argsHealth -DisableButtons @('btnHealthCheck','cmbTenant','btnRefresh','btnTestUal','btnUninstall','btnInstall','btnBuild','btnExecute','btnSetupCheck','btnSetupInstall','btnSetupUpdate','btnSetupUninstall','txtOutputDir','cbHealthCloud') -Work {
        param($Sync,$TaskArgs)
        $ProgressPreference = 'SilentlyContinue'
        try {
            foreach ($entry in $TaskArgs.Definitions.GetEnumerator()) { Set-Item -LiteralPath ("Function:\" + $entry.Key) -Value ([scriptblock]::Create($entry.Value)) -ErrorAction Stop }
            $c = $TaskArgs.Config
            $rows = New-Object 'System.Collections.Generic.List[object]'
            $rows.Add((Test-MegHealthIdentity $c))
            foreach ($row in @(Get-MegCertificateHealth -Thumbprint ([string]$c.CertificateThumbprint))) { $rows.Add($row) }
            foreach ($row in @(Get-MegOutputHealth -Path $TaskArgs.Output)) { $rows.Add($row) }
            $Sync.Status = 'Checking modules and runtime...'
            foreach ($module in 'Microsoft.Graph.Authentication','ExchangeOnlineManagement','Microsoft-Extractor-Suite') {
                $needed = $module -eq 'Microsoft-Extractor-Suite' -or ($module -eq 'Microsoft.Graph.Authentication' -and ($TaskArgs.GraphSelected -or $TaskArgs.UalGraph -or $TaskArgs.Cloud)) -or ($module -eq 'ExchangeOnlineManagement' -and ($TaskArgs.ExoSelected -or $TaskArgs.Cloud))
                try {
                    $found = Get-Module -ListAvailable -Name $module -ErrorAction Stop | Sort-Object Version -Descending | Select-Object -First 1
                    if ($found) { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status 'PASS' -Detail ("Discovered version " + $found.Version + '; discovery only, not import or cmdlet availability.'))) }
                    else { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status $(if ($needed) {'FAIL'} else {'WARN'}) -Detail 'Not discovered in current module paths.')) }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check $module -Status 'UNVERIFIED' -Detail 'Module discovery failed.')) }
            }
            $pwsh = Get-Command pwsh.exe -ErrorAction SilentlyContinue
            if ($TaskArgs.UalGraph -and -not $pwsh) { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'WARN' -Detail 'PowerShell 7 not found; Graph UAL queries may fail under Windows PowerShell 5.1.')) }
            elseif ($pwsh) { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'UNVERIFIED' -Detail 'PowerShell 7 executable discovered; its version and module compatibility were not independently checked.')) }
            else { $rows.Add((ConvertTo-MegHealthRow -Check 'PowerShell runtime' -Status 'PASS' -Detail 'Windows PowerShell available; no Graph UAL date selection detected.')) }

            $localOK = -not @($rows | Where-Object { $_.Check -in @('Tenant configuration','Local certificate','Private key','Certificate validity') -and $_.Status -in @('FAIL','UNVERIFIED') }).Count
            if (-not $TaskArgs.Cloud -or -not $localOK) {
                $reason = if (-not $TaskArgs.Cloud) { 'Cloud checks not requested.' } else { 'Local identity or certificate prerequisite not verified.' }
                foreach ($check in 'Graph authentication','Application permissions','Exchange authentication','Exchange audit configuration') { $rows.Add((ConvertTo-MegHealthRow -Check $check -Status 'UNVERIFIED' -Detail $reason)) }
            }
            else {
                $Sync.Status = 'Checking Microsoft Graph...'
                $graphAttempted = $false; $permissionRow = $null
                try {
                    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
                    $graphAttempted = $true
                    Connect-MgGraph -ClientId $c.AppId -TenantId $c.TenantId -CertificateThumbprint $c.CertificateThumbprint -ContextScope Process -NoWelcome -ErrorAction Stop | Out-Null
                    $ctx = Get-MgContext -ErrorAction Stop
                    if (-not $ctx -or $ctx.TenantId -ne $c.TenantId -or $ctx.ClientId -ne $c.AppId -or $ctx.AuthType -ne 'AppOnly') {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'FAIL' -Detail 'Authenticated context does not match the configured app-only identity.'))
                    }
                    else {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'PASS' -Detail 'App-only context matches configured tenant and application.'))
                        try {
                            if (-not $TaskArgs.PermissionData) { throw 'Verifier unavailable.' }
                            foreach ($entry in $TaskArgs.PermissionData.Definitions.GetEnumerator()) { Set-Item -LiteralPath ("Function:\" + $entry.Key) -Value ([scriptblock]::Create($entry.Value)) -ErrorAction Stop }
                            $endpoint = 'https://graph.microsoft.com'
                            $appId = ([guid]$c.AppId).ToString()
                            $read = { param($Uri) Invoke-MgGraphRequest -Method GET -Uri $Uri -ErrorAction Stop }
                            $apps = @(Get-MegGraphPage -Uri "$endpoint/v1.0/applications?%24filter=appId%20eq%20%27$appId%27" -Endpoint $endpoint -ReadRequest $read)
                            $principals = @(Get-MegGraphPage -Uri "$endpoint/v1.0/servicePrincipals?%24filter=appId%20eq%20%27$appId%27" -Endpoint $endpoint -ReadRequest $read)
                            if ($apps.Count -ne 1 -or $principals.Count -ne 1 -or $apps[0].appId -ne $appId -or $principals[0].appId -ne $appId) { throw 'Application lookup ambiguous.' }
                            $report = Test-MegPermissionReadback -TenantId $c.TenantId -ApplicationId $appId -ApplicationObjectId $apps[0].id -ServicePrincipalId $principals[0].id -Endpoint $endpoint -Resources $TaskArgs.PermissionData.Resources
                            $permissionRow = Get-MegPermissionHealth $report
                        }
                        catch { $permissionRow = ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Read-only application permission lookup failed or was denied.' }
                    }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Graph authentication' -Status 'FAIL' -Detail 'Graph import or certificate authentication failed; no raw credential-bearing error displayed.')) }
                finally {
                    if ($graphAttempted) { try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Graph session cleanup' -Status 'WARN' -Detail 'Disconnect could not be confirmed.')) } }
                }
                if (-not $permissionRow) { $permissionRow = ConvertTo-MegHealthRow -Check 'Application permissions' -Status 'UNVERIFIED' -Detail 'Graph identity was not verified.' }
                $rows.Add($permissionRow)
                $Sync.Status = 'Checking Exchange Online...'
                $exoAttempted = $false; $auditRow = $null
                try {
                    Import-Module ExchangeOnlineManagement -ErrorAction Stop
                    $connectArgs = @{ CertificateThumbprint = $c.CertificateThumbprint; AppId = $c.AppId; Organization = $c.PrimaryDomain; CommandName = @('Get-AdminAuditLogConfig'); ShowBanner = $false; ErrorAction = 'Stop' }
                    if ((Get-Command Connect-ExchangeOnline -ErrorAction Stop).Parameters.ContainsKey('DisableWAM')) { $connectArgs.DisableWAM = $true }
                    $exoAttempted = $true
                    Connect-ExchangeOnline @connectArgs | Out-Null
                    $connections = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object { $_.AppId -eq $c.AppId -and $_.TenantID -eq $c.TenantId -and $_.CertificateAuthentication -eq $true -and $_.State -eq 'Connected' })
                    if ($connections.Count -ne 1) {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'UNVERIFIED' -Detail 'Connection identity could not be uniquely confirmed; no audit query issued.'))
                    }
                    else {
                        $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'PASS' -Detail 'Connection metadata matches configured tenant and certificate application.'))
                        try {
                            $audit = Get-AdminAuditLogConfig -ErrorAction Stop
                            if ($null -eq $audit.UnifiedAuditLogIngestionEnabled) { throw 'Audit status unavailable.' }
                            $auditRow = if ($audit.UnifiedAuditLogIngestionEnabled -eq $true) { ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'PASS' -Detail 'Read-only query succeeded; UAL ingestion enabled.' } else { ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'WARN' -Detail 'Read-only query succeeded; UAL ingestion not enabled.' }
                        }
                        catch { $auditRow = ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'UNVERIFIED' -Detail 'Read-only audit configuration query failed or was denied.' }
                    }
                }
                catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange authentication' -Status 'FAIL' -Detail 'Exchange import, connection or identity query failed.')) }
                finally {
                    if ($exoAttempted) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null } catch { $rows.Add((ConvertTo-MegHealthRow -Check 'Exchange session cleanup' -Status 'WARN' -Detail 'Disconnect could not be confirmed.')) } }
                }
                if (-not $auditRow) { $auditRow = ConvertTo-MegHealthRow -Check 'Exchange audit configuration' -Status 'UNVERIFIED' -Detail 'Exchange identity was not verified.' }
                $rows.Add($auditRow)
            }
            $Sync.Result = @{ Rows = @($rows.ToArray()); Summary = Get-MegHealthSummary -Rows $rows.ToArray(); Tenant = [string]$c.PrimaryDomain; CheckedUtc = [datetime]::UtcNow.ToString('u') }
        }
        catch { $Sync.Error = 'Health check interrupted; no complete result is available.' }
        finally { $Sync.Done = $true }
    } -OnProgress {
        param($Sync)
        if ($Sync.Status) { Set-Status $Sync.Status }
    } -OnComplete {
        param($Sync)
        if ($Sync.Error -or -not $Sync.Result) { $controls.txtHealthSummary.Text = 'UNVERIFIED: health check did not complete.' }
        else {
            $controls.gridHealthResults.ItemsSource = @($Sync.Result.Rows)
            $sum = $Sync.Result.Summary
            $controls.txtHealthSummary.Text = '{0} | {1} | {2} | PASS {3}, WARN {4}, FAIL {5}, UNVERIFIED {6}' -f $sum.Overall,$Sync.Result.Tenant,$Sync.Result.CheckedUtc,$sum.Pass,$sum.Warn,$sum.Fail,$sum.Unverified
        }
        Set-Status ''
    }
})

$controls.btnRefresh.Add_Click({ Update-TenantList })
$controls.cmbTenant.Add_SelectionChanged({ Set-TenantField })
$controls.txtOutputDir.Add_TextChanged({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current output path.' })
$controls.cbHealthCloud.Add_Checked({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current options.' })
$controls.cbHealthCloud.Add_Unchecked({ $controls.gridHealthResults.ItemsSource = $null; $controls.txtHealthSummary.Text = 'Not checked for current options.' })

$controls.btnSelectAll.Add_Click({
    $excludeFromSelectAll = @(
        'cbShowMailboxRules',
        'cbMailboxAuditLog',
        'cbUALClassic',
        'cbEmail','cbAttachment','cbShowEmail',
        'cbSessions','cbMessageIDs',
        'cbShowTransportRules',
        'cbMessageTrace'
    )
    foreach ($key in @($exoCommands.Keys) + @($graphCommands.Keys)) {
        if ($excludeFromSelectAll -contains $key) { continue }
        if ($controls[$key]) { $controls[$key].IsChecked = $true }
    }
})

$controls.btnSelectNone.Add_Click({
    foreach ($key in @($exoCommands.Keys) + @($graphCommands.Keys)) {
        if ($controls[$key]) { $controls[$key].IsChecked = $false }
    }
})

$controls.btnBuild.Add_Click({
    $built = Get-CommandText
    if ($null -ne $built) {
        $script:lastBuildResult = $built
        $controls.txtCommands.Text = $built.Preview
    }
})

$controls.btnExecute.Add_Click({
    if (-not $script:lastBuildResult -or
        (-not $script:lastBuildResult.Graph -and -not $script:lastBuildResult.Exo)) {
        $controls.txtErrors.Text = 'Nothing to execute - click Build Commands first.'
        return
    }

    if ($script:lastBuildResult.TenantId -ne $controls.txtTenantId.Text -or $script:lastBuildResult.AppId -ne $controls.txtAppId.Text -or $script:lastBuildResult.OutputRoot -ne $controls.txtOutputDir.Text -or $script:lastBuildResult.CertificateThumbprint -ne $controls.txtThumbprint.Text -or $script:lastBuildResult.PrimaryDomain -ne $controls.txtDomain.Text) {
        $controls.txtErrors.Text = 'Tenant or output changed. Build Commands again before executing.'
        return
    }

    $windowCount = 0
    if ($script:lastBuildResult.Graph) { $windowCount++ }
    if ($script:lastBuildResult.Exo)   { $windowCount++ }

    $prompt = if ($windowCount -eq 2) {
        'Run Graph and Exchange Online in two separate PowerShell windows in parallel?'
    } else {
        'Run the generated commands in a new PowerShell window?'
    }
    $result = [System.Windows.MessageBox]::Show($prompt, 'Execute',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Question)
    if ($result -ne [System.Windows.MessageBoxResult]::Yes) { return }

    $runStamp = (Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N')

    try {
    if ($script:lastBuildResult.Graph) {
        # Get-UALGraph 400s under Windows PowerShell 5.1: ConvertTo-Json serializes the
        # query dates as "\/Date(ms)\/" which the Graph API rejects. PS7 emits ISO 8601,
        # so prefer pwsh for the Graph window when it is installed.
        $graphPsExe = if (Get-Command pwsh.exe -ErrorAction SilentlyContinue) { 'pwsh.exe' } else { 'powershell.exe' }
        if ($graphPsExe -eq 'powershell.exe' -and $script:lastBuildResult.Graph -match 'Get-UALGraph') {
            $controls.txtWarnings.Text = 'PowerShell 7 (pwsh) not found - Get-UALGraph is known to fail with BadRequest under Windows PowerShell 5.1. Install PowerShell 7 to run UAL Graph searches.'
        }
        $tempGraph = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                     "M365_GUI_Graph_$([guid]::NewGuid().ToString('N')).ps1")
        Set-Content -LiteralPath $tempGraph -Value (Format-StagedCommand -Body $script:lastBuildResult.Graph -Phase 'Graph' -RunStamp $runStamp -CaseReference $controls.txtReportCase.Text -Examiner $controls.txtReportExaminer.Text) -Encoding UTF8 -ErrorAction Stop
        Start-Process $graphPsExe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempGraph)) -ErrorAction Stop
    }
    if ($script:lastBuildResult.Exo) {
        $tempExo = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                   "M365_GUI_EXO_$([guid]::NewGuid().ToString('N')).ps1")
        Set-Content -LiteralPath $tempExo -Value (Format-StagedCommand -Body $script:lastBuildResult.Exo -Phase 'Exo' -RunStamp $runStamp -CaseReference $controls.txtReportCase.Text -Examiner $controls.txtReportExaminer.Text) -Encoding UTF8 -ErrorAction Stop
        Start-Process powershell.exe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempExo)) -ErrorAction Stop
    }
    } catch {
        $controls.txtErrors.Text = "Collection launch failed (a prior phase may already be running): $($_.Exception.Message)"
    }
})

$controls.btnInstall.Add_Click({
    try {
        $tempScript = Join-Path $env:TEMP ("M365_App_Install_{0}.ps1" -f ([guid]::NewGuid().ToString('N')))
        Set-Content -LiteralPath $tempScript -Value $installerScriptText -Encoding UTF8 -ErrorAction Stop

        $argList = @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempScript),
                     '-ConfigRoot',('"{0}"' -f $ConfigRoot.TrimEnd('\')))
        if ($NewCert) { $argList += '-NewCert' }

        Start-Process powershell.exe -ArgumentList $argList -ErrorAction Stop
        $controls.txtErrors.Text = ''
        Set-Status 'Installer launched in a new PowerShell window. Click Refresh when it finishes.'
    }
    catch {
        $controls.txtErrors.Text = "Failed to launch installer window: $($_.Exception.Message)"
    }
})

$controls.btnUninstall.Add_Click({
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtErrors.Text = 'Pick a tenant first.'
        return
    }
    $t = $script:tenantConfigs[$idx]
    if (-not $t.AppId -or -not $t.TenantId -or -not $t.CertificateThumbprint) {
        $controls.txtErrors.Text = 'Selected tenant is missing AppId / TenantId / CertificateThumbprint in its config.'
        return
    }
    $parsedApp = [guid]::Empty
    $parsedTenant = [guid]::Empty
    if (-not [guid]::TryParse($t.AppId, [ref]$parsedApp) -or -not [guid]::TryParse($t.TenantId, [ref]$parsedTenant) -or $t.CertificateThumbprint -notmatch '\A[0-9A-Fa-f]{40}\z') {
        $controls.txtErrors.Text = 'Selected tenant has invalid application ID, tenant ID or certificate thumbprint.'
        return
    }
    $tenantFolder = Join-Path $ConfigRoot $t.FolderName
    $domainLabel  = if ($t.PrimaryDomain) { $t.PrimaryDomain } else { $t.FolderName }

    $confirm = [System.Windows.MessageBox]::Show(
        ("Uninstall the M365 App from tenant '{0}'?`r`n`r`nThis deletes the Azure AD application (AppId {1}).`r`nAll local configuration and evidence in '{2}' will be retained.`r`nCloud deletion cannot be undone." -f $domainLabel, $t.AppId, $tenantFolder),
        'Confirm Uninstall',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Warning)
    if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }

    $appIdLit        = $parsedApp.ToString()
    $tenantIdLit     = $parsedTenant.ToString()
    $thumbLit        = $t.CertificateThumbprint.Replace("'", "''")
    $domainLit       = Format-MegLiteral "Uninstall M365 App - tenant $domainLabel"

    $uninstallScript = @"
`$ErrorActionPreference = 'Continue'
Write-Host '============================================================'
Write-Host $domainLit
Write-Host '============================================================'

try {
    Get-Module Microsoft.Graph* | Remove-Module -Force -ErrorAction SilentlyContinue
    Import-Module Microsoft.Graph.Authentication -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Applications  -Force -ErrorAction Stop
}
catch {
    Write-Host "[ERROR] Failed to import Microsoft.Graph modules: `$(`$_.Exception.Message)" -ForegroundColor Red
    Read-Host 'Press Enter to close'
    return
}

Write-Host 'Connecting to Microsoft Graph (cert auth, app-only)...'
try {
    Connect-MgGraph -ClientId '$appIdLit' -TenantId '$tenantIdLit' -CertificateThumbprint '$thumbLit' -NoWelcome -ErrorAction Stop
    `$context = Get-MgContext -ErrorAction Stop
    if (-not `$context -or `$context.TenantId -ne '$tenantIdLit' -or `$context.ClientId -ne '$appIdLit') { throw 'Authenticated tenant or application mismatch; uninstall aborted.' }
    Write-Host '  [OK] Connected as the application (no user sign-in).' -ForegroundColor Green
}
catch {
    Write-Host "[ERROR] Connect-MgGraph (cert) failed: `$(`$_.Exception.Message)" -ForegroundColor Red
    Write-Host '  Cert auth requires Application.ReadWrite.All consent on the app.' -ForegroundColor Yellow
    Read-Host 'Press Enter to close'
    return
}

Write-Host "Looking up application by AppId $appIdLit..."
try {
    `$appResp = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/applications?`$filter=appId eq ''$appIdLit''' -ErrorAction Stop
    `$targetApps = @(`$appResp.value | Where-Object { `$_.appId -eq '$appIdLit' })
    if (`$targetApps.Count -eq 0) {
        Write-Host '[WARN] No application found with that AppId.' -ForegroundColor Yellow
    }
    elseif (`$targetApps.Count -gt 1) {
        Write-Host "[ABORT] Filter returned `$(`$targetApps.Count) applications for one AppId - refusing to delete (safety guard)." -ForegroundColor Red
    }
    else {
        `$app = `$targetApps[0]
        if (`$app.appId -ne '$appIdLit') {
            Write-Host "[ABORT] App `$(`$app.id) appId mismatch (`$(`$app.appId)) - refusing to delete." -ForegroundColor Red
        }
        else {
            Write-Host "Deleting application object `$(`$app.id)..."
            try {
                Invoke-MgGraphRequest -Method DELETE -Uri "https://graph.microsoft.com/v1.0/applications/`$(`$app.id)" -ErrorAction Stop
                Write-Host "  [OK] Application deleted." -ForegroundColor Green
            }
            catch {
                Write-Host "[ERROR] Application delete failed: `$(`$_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}
catch {
    Write-Host "[ERROR] Application lookup failed: `$(`$_.Exception.Message)" -ForegroundColor Red
}

try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Warning "Graph disconnect failed: `$(`$_.Exception.Message)" }

Write-Host ''
Write-Host 'Local configuration and evidence retained. Review the cloud operation result above.'
Read-Host 'Press Enter to close'
"@

    try {
        $tempScript = Join-Path $env:TEMP ("M365_App_Uninstall_{0}.ps1" -f ([guid]::NewGuid().ToString('N')))
        Set-Content -LiteralPath $tempScript -Value $uninstallScript -Encoding UTF8 -ErrorAction Stop
        Start-Process powershell.exe -ArgumentList @('-NoExit','-ExecutionPolicy','Bypass','-File',(Format-MegProcessPath $tempScript)) -ErrorAction Stop
        $controls.txtErrors.Text = ''
        Set-Status "Uninstall launched for '$domainLabel'. Click Refresh when it finishes."
    }
    catch {
        $controls.txtErrors.Text = "Failed to launch uninstall window: $($_.Exception.Message)"
    }
})

$controls.btnSetupSelectAll.Add_Click({
    foreach ($key in $setupItems.Keys) {
        if ($controls[$key]) { $controls[$key].IsChecked = $true }
    }
})

$controls.btnSetupSelectNone.Add_Click({
    foreach ($key in $setupItems.Keys) {
        if ($controls[$key]) { $controls[$key].IsChecked = $false }
    }
})

$controls.btnSetupCheck.Add_Click({ Invoke-SetupAction -Action 'Check' })
$controls.btnSetupInstall.Add_Click({ Invoke-SetupAction -Action 'Install' })
$controls.btnSetupUpdate.Add_Click({ Invoke-SetupAction -Action 'Update' })
$controls.btnSetupUninstall.Add_Click({ Invoke-SetupAction -Action 'Uninstall' })


$controls.btnTestUal.Add_Click({
    $idx = $controls.cmbTenant.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:tenantConfigs.Count) {
        $controls.txtErrors.Text = 'Pick a tenant first.'
        return
    }
    $t = $script:tenantConfigs[$idx]
    if (-not $t.AppId -or -not $t.CertificateThumbprint -or -not $t.PrimaryDomain) {
        $controls.txtErrors.Text = 'Selected tenant is missing AppId / Thumbprint / PrimaryDomain in its config.'
        return
    }

    $controls.txtErrors.Text = ''
    Set-Status "Connecting to Exchange Online for $($t.PrimaryDomain)..."

    Start-AsyncTask `
        -TaskArgs @{
            AppId      = [string]$t.AppId
            Thumbprint = [string]$t.CertificateThumbprint
            Domain     = [string]$t.PrimaryDomain
        } `
        -DisableButtons @('btnTestUal', 'btnUninstall', 'btnRefresh') `
        -Work {
            param($Sync, $TaskArgs)

            # EXO v3 lazy-loads cmdlets on first use; that step writes a progress bar
            # that can block a background runspace. Silence progress so the first
            # cmdlet call (Get-AdminAuditLogConfig) cannot hang on it.
            $ProgressPreference = 'SilentlyContinue'

            try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { $Sync.Log += "Execution policy change failed: $($_.Exception.Message)`r`n" }

            try {
                $Sync.Status = 'Importing ExchangeOnlineManagement...'
                Import-Module ExchangeOnlineManagement -ErrorAction Stop
            }
            catch {
                $Sync.Error = "ExchangeOnlineManagement module not available: $($_.Exception.Message)"
                $Sync.Done = $true
                return
            }

            $connected = $false
            try {
                $Sync.Status = "Connecting to Exchange Online for $($TaskArgs.Domain)..."
                # -CommandName limits cmdlet generation to just what we need, so the
                #   first call doesn't trigger a large auto-module load (the hang point).
                # -DisableWAM avoids the WAM/window-handle path that newer modules
                #   (>=3.9.0) default to, which has no window handle in this runspace.
                Connect-ExchangeOnline -CertificateThumbprint $TaskArgs.Thumbprint -AppId $TaskArgs.AppId -Organization $TaskArgs.Domain -CommandName 'Get-AdminAuditLogConfig' -DisableWAM -ShowBanner:$false -ErrorAction Stop
                $connected = $true
            }
            catch {
                $Sync.Error = "Connect-ExchangeOnline failed: $($_.Exception.Message)"
                $Sync.Done = $true
                return
            }

            try {
                $Sync.Status = 'Querying audit log configuration...'
                $cfg = Get-AdminAuditLogConfig -ErrorAction Stop
                $Sync.Result = @{
                    Domain   = [string]$TaskArgs.Domain
                    Enabled  = [bool]$cfg.UnifiedAuditLogIngestionEnabled
                    OptInRaw = [string]$cfg.UnifiedAuditLogFirstOptInDate
                }
            }
            catch {
                $Sync.Error = "Get-AdminAuditLogConfig failed: $($_.Exception.Message)"
            }
            finally {
                if ($connected) {
                    $Sync.Status = 'Disconnecting...'
                    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop } catch { $Sync.Log += "Exchange disconnect failed: $($_.Exception.Message)`r`n" }
                }
                $Sync.Done = $true
            }
        } `
        -OnProgress {
            param($Sync)
            if ($Sync.Status) { Set-Status $Sync.Status }
        } `
        -OnComplete {
            param($Sync)
            if ($Sync.Log) { $controls.txtWarnings.Text = $Sync.Log }
            if ($Sync.Error) {
                $controls.txtErrors.Text = $Sync.Error
                Set-Status ''
                return
            }
            if (-not $Sync.Result) { Set-Status ''; return }

            $domain  = [string]$Sync.Result.Domain
            $enabled = [bool]$Sync.Result.Enabled
            $statusText = if ($enabled) { 'ENABLED' } else { 'DISABLED' }

            $optInRaw = $Sync.Result.OptInRaw
            $optInDisplay = $null
            if (-not [string]::IsNullOrWhiteSpace([string]$optInRaw)) {
                try {
                    $optInDate = [DateTime]$optInRaw
                    $optInDisplay = $optInDate.ToString('yyyy-MM-dd HH:mm:ss')
                }
                catch {
                    $optInDisplay = [string]$optInRaw
                }
            }

            $msg = if ($enabled) {
                if ($optInDisplay) {
                    "Unified Audit Log is ENABLED for $domain.`r`nFirst opt-in date: $optInDisplay"
                } else {
                    "Unified Audit Log is ENABLED for $domain.`r`nFirst opt-in date: (not recorded)"
                }
            } else {
                $disabledMsg = "Unified Audit Log is DISABLED for $domain."
                if ($optInDisplay) {
                    $disabledMsg += "`r`nPrevious first opt-in date: $optInDisplay"
                }
                $disabledMsg += "`r`n`r`nTo enable, an Exchange admin can run:`r`n  Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled `$true"
                $disabledMsg
            }
            $icon = if ($enabled) { [System.Windows.MessageBoxImage]::Information } else { [System.Windows.MessageBoxImage]::Warning }
            [System.Windows.MessageBox]::Show($msg, 'UAL Status', [System.Windows.MessageBoxButton]::OK, $icon)

            $statusLine = "UAL for ${domain}: $statusText"
            if ($optInDisplay) { $statusLine += " (opt-in: $optInDisplay)" }
            Set-Status $statusLine
        }
})

$controls.btnExit.Add_Click({ $window.Close() })

# Grey/un-grey per-cmdlet option panels as their cmdlet checkboxes change.
# Checked/Unchecked also fire on programmatic changes, so Select Standard /
# Select None need no extra handling.
foreach ($depList in $script:expanderDeps.Values) {
    foreach ($cbName in $depList) {
        if ($controls[$cbName]) {
            $controls[$cbName].Add_Checked({ Update-ExpanderState })
            $controls[$cbName].Add_Unchecked({ Update-ExpanderState })
        }
    }
}

$controls.cbUalAll.Add_Checked({ Update-UalRangeFieldState })
$controls.cbUalAll.Add_Unchecked({ Update-UalRangeFieldState })

$window.Add_Closing({
    if ($script:AsyncJob) {
        $script:AsyncTimer.Stop()
        try { $script:AsyncJob.PowerShell.Stop() } catch { Write-Warning "Background task stop failed: $($_.Exception.Message)" }
        try { $script:AsyncJob.Runspace.Close() } catch { Write-Warning "Background runspace close failed: $($_.Exception.Message)" }
        $script:AsyncJob = $null
    }
})

# ----------------------------------------
# Temp script cleanup
# ----------------------------------------
# Execute / Install / Uninstall write generated .ps1 files to %TEMP% and launch
# them in separate -NoExit windows, so they can't be deleted inline. Sweep
# leftovers from previous runs at startup. The age guard avoids deleting a file
# that a window just launched (or a concurrent GUI instance) may still be reading.
function Remove-StaleTempScript {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Low')]
    param()
    $patterns = @(
        'M365_GUI_Graph_*.ps1',
        'M365_GUI_EXO_*.ps1',
        'M365_App_Install_*.ps1',
        'M365_App_Uninstall_*.ps1'
    )
    $cutoff = (Get-Date).AddMinutes(-10)
    foreach ($pattern in $patterns) {
        Get-ChildItem -Path $env:TEMP -Filter $pattern -File -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt $cutoff } |
            ForEach-Object { if ($PSCmdlet.ShouldProcess($_.FullName, "Remove stale temporary script")) { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue } }
    }
}

# Keep new validation messages visible even when the user collapsed the panel.
foreach ($name in 'txtErrors','txtWarnings') {
    $controls[$name].Add_TextChanged({
        if (-not [string]::IsNullOrWhiteSpace($this.Text)) { $controls.expValidation.IsExpanded = $true }
    })
}

# ----------------------------------------
# Initial state
# ----------------------------------------
Remove-StaleTempScript
$script:tenantConfigs = @()
Update-TenantList
Update-ExpanderState
Update-UalRangeFieldState

[void]$window.ShowDialog()
