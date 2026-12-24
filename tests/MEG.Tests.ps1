BeforeAll {
    $sourcePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Microsoft_Extractor_GUI.ps1'
    $tokens = $null
    $script:parseErrors = $null
    $script:ast = [System.Management.Automation.Language.Parser]::ParseFile($sourcePath, [ref]$tokens, [ref]$script:parseErrors)
    if ($script:parseErrors.Count) { throw ($script:parseErrors | Out-String) }

    # Import only explicitly reviewed, offline helper definitions. Never dot-source
    # the application, which starts WPF and has tenant-management capabilities.
    $helpers = 'Split-MultiValue','Format-InternetMessageId','Format-CommaString','Format-PsArray','Get-TenantConfig','Add-WrappedCmdlet','Format-StagedCommand','Format-MegLiteral','ConvertTo-MegPositiveInteger','Format-MegProcessPath','Get-CmdletOwnFlag','Get-MegSelectedOutputFlag','Get-MegCollectionDateTail','Get-GlobalFlag','ConvertTo-MegUalInterval','ConvertTo-MegUalResultLimit','Get-MegUalDateTail','Get-MegUalUtcDay','Get-UalOptionFlag','Remove-OldModuleVersion','Invoke-ModuleUninstall','ConvertTo-MegHealthRow','Get-MegHealthSummary','Test-MegHealthIdentity','Get-MegCertificateHealth','Get-MegOutputHealth','Get-MegPermissionHealth','Get-MegHealthReadbackDefinition','Protect-MegReportText','Get-MegReportOutput','Write-MegCollectionReport','ConvertTo-MegModuleStatusRow'
    foreach ($name in $helpers) {
        $nodes = @($script:ast.FindAll({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }, $false))
        if ($nodes.Count -ne 1) { throw "Expected exactly one function: $name" }
        . ([scriptblock]::Create($nodes[0].Extent.Text))
    }

    $script:installerAst = $script:ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and
        $node.Left.Extent.Text -eq '$installerScriptText'
    }, $false)
    $script:xamlAst = $script:ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and
        $node.Left.Extent.Text -eq '[xml]$xaml'
    }, $false)
}

Describe 'Application structure' {
    It 'parses without errors' {
        $script:parseErrors.Count | Should -Be 0
    }

    It 'contains exactly one application version' {
        $source = $script:ast.Extent.Text
        $matchesFound = [regex]::Matches($source, '(?m)^\$script:MegVersion = ''(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)''\r?$')
        $matchesFound.Count | Should -Be 1
    }

    It 'keeps application and embedded installer versions synchronized' {
        $app = [regex]::Matches($script:ast.Extent.Text, '(?m)^\$script:MegVersion = ''([^'']+)''\r?$')
        $app.Count | Should -Be 1
        $script:installerAst | Should -Not -BeNullOrEmpty
        $literal = $script:installerAst.Right.Find({
            param($node)
            $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
        }, $false)
        $literal | Should -Not -BeNullOrEmpty
        $installer = [regex]::Matches($literal.Value, '(?m)^\$ScriptVersion = "([^"]+)"\r?$')
        $installer.Count | Should -Be 1
        $installer[0].Groups[1].Value | Should -BeExactly $app[0].Groups[1].Value
    }

    It 'contains a syntactically valid embedded installer' {
        $script:installerAst | Should -Not -BeNullOrEmpty
        $literal = $script:installerAst.Right.Find({
            param($node)
            $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
        }, $false)
        $literal | Should -Not -BeNullOrEmpty
        $t = $null
        $e = $null
        [void][System.Management.Automation.Language.Parser]::ParseInput($literal.Value, [ref]$t, [ref]$e)
        $e.Count | Should -Be 0
    }

    It 'contains valid XAML with unique named controls' {
        $script:xamlAst | Should -Not -BeNullOrEmpty
        $literal = $script:xamlAst.Right.Find({
            param($node)
            $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
        }, $false)
        [xml]$layout = $literal.Value
        $layout.DocumentElement.LocalName | Should -Be 'Window'
        $names = @($layout.SelectNodes("//*[@*[local-name()='Name']]") | ForEach-Object { $_.GetAttribute('Name') } | Where-Object { $_ })
        $names.Count | Should -BeGreaterThan 0
        @($names | Group-Object | Where-Object Count -gt 1).Count | Should -Be 0
    }
}

Describe 'Collection input formatting' {
    It 'splits mixed delimiters and strips pasted quotes' {
        $actual = Split-MultiValue ' "alpha", beta; gamma '
        $actual.Count | Should -Be 3
        ($actual -join '|') | Should -Be 'alpha|beta|gamma'
    }

    It 'preserves a single value as an array' {
        $actual = Split-MultiValue 'alice@example.com'
        ($actual -is [array]) | Should -BeTrue
        $actual[0] | Should -Be 'alice@example.com'
    }

    It 'returns an empty array for blank input' {
        (Split-MultiValue ' , ; ').Count | Should -Be 0
    }

    It 'preserves spaces in comma-only operation names' {
        $actual = Split-MultiValue 'Add user.,Reset user password.' -CommaOnly
        ($actual -join '|') | Should -Be 'Add user.|Reset user password.'
    }

    It 'normalizes message IDs with angle brackets' {
        Format-InternetMessageId ' <abc@example.com> ' | Should -Be '<abc@example.com>'
        Format-InternetMessageId 'abc@example.com' | Should -Be '<abc@example.com>'
    }

    It 'returns an empty string for blank message IDs' {
        Format-InternetMessageId ' ' | Should -Be ''
    }

    It 'formats comma-string parameters' {
        Format-CommaString @('alice','bob') | Should -Be "'alice,bob'"
    }

    It 'formats array parameters' {
        Format-PsArray @('alice','bob') | Should -Be "'alice','bob'"
    }
}

Describe 'Offline tenant discovery' {
    It 'returns no tenants when the root does not exist' {
        @(Get-TenantConfig (Join-Path $TestDrive 'missing')).Count | Should -Be 0
    }

    It 'reads a complete config and identifies missing fields' {
        $dir = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'complete/Config') -Force
        '{"AppId":"fake-app","TenantId":"fake-tenant","CertificateThumbprint":"fake-thumbprint","PrimaryDomain":"example.invalid"}' |
            Set-Content (Join-Path $dir.FullName 'm365Config.json')
        $partial = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'partial/Config') -Force
        '{"AppId":"fake-app"}' | Set-Content (Join-Path $partial.FullName 'm365Config.json')
        $result = @(Get-TenantConfig $TestDrive)
        ($result | Where-Object FolderName -eq 'complete').MissingFields.Count | Should -Be 0
        ($result | Where-Object FolderName -eq 'partial').MissingFields | Should -Contain 'TenantId'
    }

    It 'reports malformed JSON rather than silently ignoring it' {
        $dir = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'broken/Config') -Force
        '{not-json' | Set-Content (Join-Path $dir.FullName 'm365Config.json')
        $result = Get-TenantConfig $TestDrive | Where-Object FolderName -eq 'broken'
        $result.ParseError | Should -Not -BeNullOrEmpty
        $result.MissingFields | Should -Contain '*** PARSE ERROR ***'
    }
}

Describe 'Error handling regressions' {
    It 'contains no empty catch blocks in the GUI or embedded installer' {
        $empty = { param($node) $node -is [System.Management.Automation.Language.CatchClauseAst] -and $node.Body.Statements.Count -eq 0 }
        @($script:ast.FindAll($empty, $true)).Count | Should -Be 0
        $literal = $script:installerAst.Right.Find({
            param($node)
            $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
        }, $false)
        $t = $null
        $e = $null
        $installer = [System.Management.Automation.Language.Parser]::ParseInput($literal.Value, [ref]$t, [ref]$e)
        $e.Count | Should -Be 0
        @($installer.FindAll($empty, $true)).Count | Should -Be 0
    }

    It 'records a nonterminating collection error and continues to the next command' {
        $sb = New-Object System.Text.StringBuilder
        Add-WrappedCmdlet -Sb $sb -Label 'first' -Line 'Write-Error "synthetic failure"'
        Add-WrappedCmdlet -Sb $sb -Label 'second' -Line '$script:megTestContinued = $true'
        $script:m365Failures = @()
        $script:megTestContinued = $false
        try {
            $ErrorActionPreference = 'Stop'
            & ([scriptblock]::Create($sb.ToString()))
            $script:m365Failures.Count | Should -Be 1
            $script:m365Failures[0] | Should -Be 'first'
            $script:megTestContinued | Should -BeTrue
        }
        finally {
            Remove-Variable m365Failures,megTestContinued -Scope Script -ErrorAction SilentlyContinue
        }
    }

    It 'treats labels as literal text rather than executable expressions' {
        $sb = New-Object System.Text.StringBuilder
        $label = 'user''s "$($undefinedVariable)"'
        Add-WrappedCmdlet -Sb $sb -Label $label -Line 'throw "synthetic"'
        $script:m365Failures = @()
        try {
            & ([scriptblock]::Create($sb.ToString()))
            $script:m365Failures[0] | Should -BeExactly $label
        }
        finally {
            Remove-Variable m365Failures -Scope Script -ErrorAction SilentlyContinue
        }
    }
}

Describe 'Generated collection lifecycle' {
    BeforeEach {
        $ConfigRoot = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $tenant = Join-Path $ConfigRoot 'tenant'
        $output = Join-Path $ConfigRoot 'output'
        New-Item -ItemType Directory -Path $tenant -Force | Out-Null
        $controls = @{
            cmbTenant = @{ SelectedIndex = 0 }
            txtOutputDir = @{ Text = $output }
        }
        $script:tenantConfigs = @(@{ FolderName = 'tenant' })
        $stamp = 'offline-test'
        # Stub environment-only setup; never load real modules or change policy.
        Mock Import-Module {}
        Mock Set-ExecutionPolicy {}
        $originalLocation = Get-Location
    }

    AfterEach {
        Set-Location -LiteralPath $originalLocation.Path
        Remove-Variable tenantConfigs,m365Failures,megTestCollected -Scope Script -ErrorAction SilentlyContinue
    }

    It 'does not collect after a simulated authentication failure' {
        $script:megTestCollected = $false
        $body = "Write-Error 'synthetic authentication failure'" + [Environment]::NewLine + '$script:megTestCollected = $true' + [Environment]::NewLine
        $generated = Format-StagedCommand -Body $body -Phase Graph -RunStamp $stamp
        { & ([scriptblock]::Create($generated)) } | Should -Throw '*Collection phase incomplete*'
        $script:megTestCollected | Should -BeFalse
        $script:m365Failures | Should -Contain 'Phase initialization or cleanup'
    }

    It 'preserves both files when a destination collision occurs' {
        $final = Join-Path $output "$stamp\Graph"
        New-Item -ItemType Directory -Path $final -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $final 'evidence.txt') -Value 'original'
        $body = "Set-Content -LiteralPath 'evidence.txt' -Value 'new evidence'" + [Environment]::NewLine
        $generated = Format-StagedCommand -Body $body -Phase Graph -RunStamp $stamp
        { & ([scriptblock]::Create($generated)) } | Should -Throw '*Collection phase incomplete*'
        (Get-Content -LiteralPath (Join-Path $final 'evidence.txt')) | Should -BeExactly 'original'
        (Get-Content -LiteralPath (Join-Path $tenant "_staging\${stamp}_Graph\evidence.txt")) | Should -BeExactly 'new evidence'
        $script:m365Failures | Should -Contain 'Evidence transfer failed'
    }

    It 'reports incomplete collection while retaining successfully collected output' {
        $sb = New-Object System.Text.StringBuilder
        Add-WrappedCmdlet -Sb $sb -Label 'failed command' -Line 'Write-Error "synthetic failure"'
        Add-WrappedCmdlet -Sb $sb -Label 'successful command' -Line 'Set-Content -LiteralPath "evidence.txt" -Value "collected"'
        $generated = Format-StagedCommand -Body $sb.ToString() -Phase Exo -RunStamp $stamp
        { & ([scriptblock]::Create($generated)) } | Should -Throw '*Collection phase incomplete*'
        $script:m365Failures | Should -Contain 'failed command'
        $report = Get-Content -LiteralPath (Join-Path $output "$stamp\Exo\Collection_Summary.json") -Raw | ConvertFrom-Json
        $report.Status | Should -Be 'IncompleteOrErrors'
        $report.Commands.Count | Should -Be 2
        $report.Commands[0].Status | Should -Be 'Failed'
        $report.Commands[1].Status | Should -Be 'CompletedWithoutReportedError'
        $report.Output.FileCount | Should -Be 1
        (Get-Content -LiteralPath (Join-Path $output "$stamp\Exo\evidence.txt")) | Should -BeExactly 'collected'
    }
}

Describe 'Security safeguards' {
    BeforeAll {
        $script:securityInstaller = $script:installerAst.Right.Find({
            param($node)
            $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
        }, $false).Value
    }

    It 'requests a nonexportable certificate private key' {
        $script:securityInstaller | Should -Match '-KeyExportPolicy NonExportable\b'
        $script:securityInstaller | Should -Not -Match '-KeyExportPolicy Exportable\b'
    }

    It 'requires explicit tenant confirmation before provisioning' {
        $script:securityInstaller | Should -Match 'if \(\$tenantId -ne \$context.TenantId\)'
        $script:securityInstaller | Should -Match 'if \(\$confirmation -ne \$tenantId\)'
        $script:securityInstaller.IndexOf('Type the tenant ID shown above') | Should -BeLessThan $script:securityInstaller.IndexOf('Function New-M365Application')
    }

    It 'does not overwrite configuration after a certificate upload exception' {
        $script:securityInstaller | Should -Match 'Certificate upload failed; existing configuration will not be replaced\."\s+-Level "ERROR"\s+throw'
    }

    It 'preserves local tenant evidence on uninstall and checks authenticated identity' {
        $uninstall = $script:ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and
            $node.Left.Extent.Text -eq '$uninstallScript'
        }, $true)
        $uninstall | Should -Not -BeNullOrEmpty
        $uninstall.Extent.Text | Should -Not -Match '(?im)^\s*Remove-Item\b'
        $uninstall.Extent.Text | Should -Match 'Authenticated tenant or application mismatch'
        $uninstall.Extent.Text | Should -Match 'Local configuration and evidence retained'
    }
}

Describe 'Read-only permission verification' {
    BeforeAll {
        $literal = $script:installerAst.Right.Find({
            param($node)
            $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
        }, $false)
        $tokens = $null
        $errors = $null
        $parsed = [System.Management.Automation.Language.Parser]::ParseInput($literal.Value, [ref]$tokens, [ref]$errors)
        if ($errors.Count) { throw 'Installer parse failure' }
        foreach ($name in 'Get-MegGraphPage','Test-MegPermissionReadback') {
            $nodes = @($parsed.FindAll({
                param($node)
                $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
            }, $false))
            if ($nodes.Count -ne 1) { throw "Expected one helper: $name" }
            . ([scriptblock]::Create($nodes[0].Extent.Text))
        }
    }
    BeforeEach {
        $tenantId = '00000000-0000-0000-0000-000000000001'
        $applicationId = '00000000-0000-0000-0000-000000000002'
        $objectId = '00000000-0000-0000-0000-000000000003'
        $principalId = '00000000-0000-0000-0000-000000000004'
        $graphApp = '00000003-0000-0000-c000-000000000000'
        $exoApp = '00000002-0000-0ff1-ce00-000000000000'
        $graphSp = '00000000-0000-0000-0000-000000000005'
        $exoSp = '00000000-0000-0000-0000-000000000006'
        $permissionId = 'e2a3a72e-5f79-4c64-b1b1-878b674786c9'
        $roleTemplate = '29232cdf-9323-42fd-ade2-1d097af3e4de'
        $roleId = '00000000-0000-0000-0000-000000000007'
        $endpoint = 'https://graph.microsoft.com'
        $resources = @(
            @{ Label = 'Graph'; AppId = $graphApp; Permissions = @(@{ id = $permissionId; type = 'Role' }) },
            @{ Label = 'Exchange'; AppId = $exoApp; Permissions = @(@{ id = $permissionId; type = 'Role' }) }
        )
        $manifest = @(
            @{ resourceAppId = $graphApp; resourceAccess = $resources[0].Permissions },
            @{ resourceAppId = $exoApp; resourceAccess = $resources[1].Permissions }
        )
        $definition = @{ id = $permissionId; value = 'Synthetic.Read'; isEnabled = $true; allowedMemberTypes = @('Application') }
        $graphGrant = @{ principalId = $principalId; resourceId = $graphSp; appRoleId = $permissionId }
        $exoGrant = @{ principalId = $principalId; resourceId = $exoSp; appRoleId = $permissionId }
        $graphUri = "$endpoint/v1.0/servicePrincipals?%24filter=appId%20eq%20%27$graphApp%27&%24select=id,appId,appRoles"
        $exoUri = "$endpoint/v1.0/servicePrincipals?%24filter=appId%20eq%20%27$exoApp%27&%24select=id,appId,appRoles"
        $assignUri = "$endpoint/v1.0/servicePrincipals/$principalId/appRoleAssignments"
        $memberUri = "$endpoint/v1.0/directoryRoles/$roleId/members"
        $script:megResponses = @{
            "$endpoint/v1.0/applications/$objectId" = @{ id = $objectId; appId = $applicationId; requiredResourceAccess = $manifest }
            "$endpoint/v1.0/servicePrincipals/$principalId" = @{ id = $principalId; appId = $applicationId }
            $graphUri = @{ value = @(@{ id = $graphSp; appId = $graphApp; appRoles = @($definition) }) }
            $exoUri = @{ value = @(@{ id = $exoSp; appId = $exoApp; appRoles = @($definition) }) }
            $assignUri = @{ value = @($graphGrant); '@odata.nextLink' = "$endpoint/v1.0/assignment-page2" }
            "$endpoint/v1.0/assignment-page2" = @{ value = @($exoGrant) }
            "$endpoint/v1.0/directoryRoles?%24filter=roleTemplateId%20eq%20%27$roleTemplate%27" = @{ value = @(@{ id = $roleId; roleTemplateId = $roleTemplate }) }
            $memberUri = @{ value = @(); '@odata.nextLink' = "$endpoint/v1.0/member-page2" }
            "$endpoint/v1.0/member-page2" = @{ value = @(@{ id = $principalId }) }
        }
        $script:megCalls = New-Object 'System.Collections.Generic.List[string]'
        $reader = {
            param($Uri)
            $script:megCalls.Add($Uri)
            if (-not $script:megResponses.ContainsKey($Uri)) { throw 'Synthetic read failure' }
            $script:megResponses[$Uri]
        }
        $ctx = { @{ TenantId = '00000000-0000-0000-0000-000000000001' } }
        $arguments = @{
            TenantId = $tenantId; ApplicationId = $applicationId; ApplicationObjectId = $objectId
            ServicePrincipalId = $principalId; Endpoint = $endpoint; Resources = $resources
            ReadRequest = $reader; ReadContext = $ctx
        }
    }

    It 'verifies both resources and follows assignment and membership pagination' {
        $report = Test-MegPermissionReadback @arguments
        $report.Status | Should -Be 'Verified'
        $report.Verified | Should -Be 2
        $report.ExchangeAdministrator | Should -Be 'Assigned'
        $script:megCalls | Should -Contain "$endpoint/v1.0/assignment-page2"
        $script:megCalls | Should -Contain "$endpoint/v1.0/member-page2"
    }

    It 'does not count a Graph role grant as consent on Exchange' {
        $script:megResponses["$endpoint/v1.0/assignment-page2"] = @{ value = @() }
        $report = Test-MegPermissionReadback @arguments
        ($report.Permissions | Where-Object Resource -eq 'Exchange').Consent | Should -Be 'Missing'
        $report.Verified | Should -Be 1
        $report.Status | Should -Be 'NotVerified'
    }

    It 'distinguishes an unavailable resource from a missing grant' {
        $script:megResponses[$exoUri] = @{ value = @() }
        $report = Test-MegPermissionReadback @arguments
        ($report.Permissions | Where-Object Resource -eq 'Exchange').Consent | Should -Be 'Unverified'
        $report.Status | Should -Be 'NotVerified'
    }

    It 'rejects disabled or wrong-type resource role definitions' {
        $script:megResponses[$exoUri].value[0].appRoles = @(@{ id = $permissionId; isEnabled = $false; allowedMemberTypes = @('User') })
        $report = Test-MegPermissionReadback @arguments
        ($report.Permissions | Where-Object Resource -eq 'Exchange').Definition | Should -Be 'DisabledOrWrongType'
        $report.Status | Should -Be 'NotVerified'
    }

    It 'distinguishes missing manifest declarations from actual consent' {
        $script:megResponses["$endpoint/v1.0/applications/$objectId"].requiredResourceAccess = @($manifest[0])
        $report = Test-MegPermissionReadback @arguments
        $row = $report.Permissions | Where-Object Resource -eq 'Exchange'
        $row.Manifest | Should -Be 'Missing'
        $row.Consent | Should -Be 'Granted'
        $report.Status | Should -Be 'NotVerified'
    }

    It 'does not report partial assignment reads as verified' {
        $script:megResponses.Remove("$endpoint/v1.0/assignment-page2")
        $report = Test-MegPermissionReadback @arguments
        $report.AssignmentReadComplete | Should -BeFalse
        $report.Verified | Should -Be 0
        $report.Status | Should -Be 'NotVerified'
    }

    It 'reports missing Exchange Administrator membership' {
        $script:megResponses["$endpoint/v1.0/member-page2"] = @{ value = @() }
        $report = Test-MegPermissionReadback @arguments
        $report.ExchangeAdministrator | Should -Be 'Missing'
        $report.Status | Should -Be 'NotVerified'
    }

    It 'distinguishes role lookup failure from absent membership' {
        $script:megResponses.Remove("$endpoint/v1.0/member-page2")
        $report = Test-MegPermissionReadback @arguments
        $report.ExchangeAdministrator | Should -Be 'Unverified'
        $report.Status | Should -Be 'NotVerified'
    }

    It 'does not query any application data when tenant identity differs' {
        $arguments.ReadContext = { @{ TenantId = '00000000-0000-0000-0000-000000000099' } }
        $report = Test-MegPermissionReadback @arguments
        $report.IdentityVerified | Should -BeFalse
        $script:megCalls.Count | Should -Be 0
        $report.Status | Should -Be 'NotVerified'
    }

    It 'rejects pagination to a different host' {
        $script:megResponses[$assignUri]['@odata.nextLink'] = 'https://example.invalid/page'
        $report = Test-MegPermissionReadback @arguments
        $report.AssignmentReadComplete | Should -BeFalse
        $script:megCalls | Should -Not -Contain 'https://example.invalid/page'
    }

    It 'reports unexpected assignments on a reviewed resource without modifying them' {
        $unexpected = @{ principalId = $principalId; resourceId = $graphSp; appRoleId = '00000000-0000-0000-0000-000000000099' }
        $script:megResponses["$endpoint/v1.0/assignment-page2"].value += $unexpected
        $report = Test-MegPermissionReadback @arguments
        @($report.ExtraAssignments).Count | Should -Be 1
        $report.ExtraAssignments[0].appRoleId | Should -Be $unexpected.appRoleId
    }
}

Describe 'Generated command safety' {
    It 'round trips literal text without evaluating expressions' {
        $value = 'a"; $($script:megCanary = 1); ''b' + [char]0x2019 + 'c'
        $script:megCanary = 0
        $actual = & ([scriptblock]::Create('Write-Output ' + (Format-MegLiteral $value)))
        $actual | Should -BeExactly $value
        $script:megCanary | Should -Be 0
    }

    It 'round trips array and comma-string values with special characters' {
        $values = @('a$($script:megCanary = 1)', "O'Brien")
        $script:megCanary = 0
        $actual = & ([scriptblock]::Create('Write-Output (' + (Format-PsArray $values) + ')'))
        $actual.Count | Should -Be 2
        $actual[0] | Should -BeExactly $values[0]
        $actual[1] | Should -BeExactly $values[1]
        $joined = & ([scriptblock]::Create('Write-Output ' + (Format-CommaString $values)))
        $joined | Should -BeExactly ($values -join ',')
        $script:megCanary | Should -Be 0
    }

    It 'generates a literal security alert filter' {
        $value = 'x"; $($script:megCanary = 1); ''' 
        $controls = @{ txtSecAlertId = @{ Text = '' }; txtSecAlertDaysBack = @{ Text = '7' }; txtSecAlertFilter = @{ Text = $value } }
        $script:megCanary = 0
        function Read-SyntheticAlert { param([int]$DaysBack, [string]$Filter) "$DaysBack|$Filter" }
        $actual = & ([scriptblock]::Create('Read-SyntheticAlert' + (Get-CmdletOwnFlag -Cmdlet 'Get-SecurityAlerts')))
        $actual | Should -BeExactly "7|$value"
        $script:megCanary | Should -Be 0
    }

    It 'validates numeric input without accepting expressions or overflow' {
        ConvertTo-MegPositiveInteger ' 007 ' | Should -BeExactly '7'
        foreach ($bad in '0','-1','1.5','2147483648','1; Write-Output bad','$(1)') {
            { ConvertTo-MegPositiveInteger $bad } | Should -Throw
        }
    }

    It 'quotes Windows temporary paths containing spaces' {
        Format-MegProcessPath 'C:\Some Folder\test.ps1' | Should -BeExactly '"C:\Some Folder\test.ps1"'
        { Format-MegProcessPath 'C:\bad"path.ps1' } | Should -Throw
    }
}

Describe 'Installer diagnostic and certificate safeguards' {
    BeforeAll {
        $literal = $script:installerAst.Right.Find({
            param($node)
            $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
        }, $false)
        $script:megInstallerText = $literal.Value
        $tokens = $null
        $errors = $null
        $parsed = [System.Management.Automation.Language.Parser]::ParseInput($literal.Value, [ref]$tokens, [ref]$errors)
        if ($errors.Count) { throw 'Installer parse failure' }
        foreach ($name in 'Protect-MegLogText','Test-MegCertificateReadback','Add-CertificateViaPatchReconstruction') {
            $node = $parsed.Find({
                param($n)
                $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name
            }, $false)
            if (-not $node) { throw "Missing helper $name" }
            . ([scriptblock]::Create($node.Extent.Text))
        }
    }

    It 'redacts credential-bearing diagnostics and retains ordinary diagnostics' {
        foreach ($secret in 'Authorization: Bearer fake-token','{"client_secret":"fake-value"}','refresh_token=example','proof: example','-----BEGIN PRIVATE KEY-----','eyJhbGciOiJub25lIn0.eyJzdWIiOiIxIn0.signature') {
            Protect-MegLogText $secret | Should -BeExactly '[REDACTED: credential-bearing diagnostic]'
        }
        Protect-MegLogText 'Graph request denied: HTTP 403' | Should -BeExactly 'Graph request denied: HTTP 403'
    }

    It 'flattens multiline diagnostic messages' {
        Protect-MegLogText ("first" + [char]13 + [char]10 + "second") | Should -BeExactly 'first  second'
    }

    BeforeEach {
        $applicationId = '00000000-0000-0000-0000-000000000002'
        $objectId = '00000000-0000-0000-0000-000000000003'
        $now = [datetime]::Parse('2026-12-22T12:00:00Z').ToUniversalTime()
        $publicBytes = [byte[]]@(1,2,3,4)
        $credential = @{ keyId = 'new-key'; type = 'AsymmetricX509Cert'; usage = 'Verify'; key = [Convert]::ToBase64String($publicBytes); startDateTime = '2026-12-21T12:00:00Z'; endDateTime = '2027-01-21T12:00:00Z' }
        $script:megCertResponse = @{ id = $objectId; appId = $applicationId; keyCredentials = @($credential, @{ keyId = 'old-key'; type = 'AsymmetricX509Cert'; usage = 'Verify'; key = 'AQ==' }) }
        $argsCert = @{ ApplicationObjectId = $objectId; ApplicationId = $applicationId; PublicBytes = $publicBytes; Now = $now; Endpoint = 'https://graph.microsoft.com'; PreserveKeyIds = @('old-key'); ReadRequest = { param($Uri) $script:megCertResponse } }
    }

    It 'verifies exact active public certificate bytes and preserved old key' {
        Test-MegCertificateReadback @argsCert | Should -BeTrue
    }

    It 'rejects missing or mismatched public certificate bytes' {
        $credential.key = 'BQY='
        { Test-MegCertificateReadback @argsCert } | Should -Throw
    }

    It 'rejects expired certificates' {
        $credential.endDateTime = '2026-12-22T11:00:00Z'
        { Test-MegCertificateReadback @argsCert } | Should -Throw
    }

    It 'rejects missing preserved credentials' {
        $script:megCertResponse.keyCredentials = @($credential)
        { Test-MegCertificateReadback @argsCert } | Should -Throw
    }

    It 'rejects wrong application identity and read failures' {
        $script:megCertResponse.appId = 'wrong'
        { Test-MegCertificateReadback @argsCert } | Should -Throw
        $argsCert.ReadRequest = { throw 'Synthetic Graph error' }
        { Test-MegCertificateReadback @argsCert } | Should -Throw
    }

    It 'refuses unsafe fallback reconstruction' {
        { Add-CertificateViaPatchReconstruction } | Should -Throw '*existing certificate credentials must be preserved*'
    }

    It 'requires certificate verification before configuration is saved' {
        $script:megInstallerText.IndexOf('if (-not (Test-MegCertificateReadback -ApplicationObjectId') | Should -BeGreaterThan 0
        $script:megInstallerText.IndexOf('if (-not (Test-MegCertificateReadback -ApplicationObjectId') | Should -BeLessThan $script:megInstallerText.IndexOf('Set-Content -LiteralPath $configFilePath')
        $script:megInstallerText | Should -Match 'Type REPLACE to confirm'
    }
}

Describe 'Module cleanup safeguards' {
    BeforeEach {
        $log = New-Object System.Text.StringBuilder
        Mock Get-InstalledModule { @([pscustomobject]@{ Version = '1.0.0' }, [pscustomobject]@{ Version = '2.0.0' }) }
        Mock Uninstall-Module {}
    }

    It 'does not uninstall anything in WhatIf mode' {
        $result = Remove-OldModuleVersion -Name 'Synthetic.Module' -KeepVersion '2.0.0' -Log $log -WhatIf
        $result.Removed | Should -Be 0
        Should -Invoke Uninstall-Module -Times 0 -Exactly
    }

    It 'retains the selected version and removes only the superseded version' {
        $result = Remove-OldModuleVersion -Name 'Synthetic.Module' -KeepVersion '2.0.0' -Log $log -Confirm:$false
        $result.Removed | Should -Be 1
        Should -Invoke Uninstall-Module -Times 1 -Exactly -ParameterFilter { $RequiredVersion -eq '1.0.0' }
        Should -Invoke Uninstall-Module -Times 0 -Exactly -ParameterFilter { $RequiredVersion -eq '2.0.0' }
    }

    It 'does not uninstall all versions when WhatIf is requested' {
        Invoke-ModuleUninstall -Name 'Synthetic.Module' -Log $log -WhatIf
        Should -Invoke Uninstall-Module -Times 0 -Exactly
    }
}

Describe 'Output directory initialization' {
    BeforeAll {
        $literal = $script:installerAst.Right.Find({
            param($node)
            $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
        }, $false)
        $tokens = $null
        $errors = $null
        $parsed = [System.Management.Automation.Language.Parser]::ParseInput($literal.Value, [ref]$tokens, [ref]$errors)
        if ($errors.Count) { throw 'Installer parse failure' }
        $node = $parsed.Find({
            param($n)
            $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Initialize-OutputDirectory'
        }, $false)
        if (-not $node) { throw 'Missing directory initializer' }
        . ([scriptblock]::Create($node.Extent.Text))
    }
    It 'does not create a missing directory under WhatIf' {
        $path = Join-Path $TestDrive 'preview-only'
        Initialize-OutputDirectory -Path $path -WhatIf
        Test-Path -LiteralPath $path | Should -BeFalse
    }
    It 'creates a missing directory and preserves existing contents' {
        $path = Join-Path $TestDrive 'existing-output'
        Initialize-OutputDirectory -Path $path -Confirm:$false
        Test-Path -LiteralPath $path -PathType Container | Should -BeTrue
        $file = Join-Path $path 'evidence.txt'
        Set-Content -LiteralPath $file -Value 'preserve'
        Initialize-OutputDirectory -Path $path -Confirm:$false
        Get-Content -LiteralPath $file | Should -BeExactly 'preserve'
    }
}

Describe 'Module cleanup return contract' {
    It 'declares and returns a hashtable' {
        $command = Get-Command Remove-OldModuleVersion -CommandType Function
        @($command.OutputType | ForEach-Object { $_.Name }) | Should -Contain 'System.Collections.Hashtable'
        Mock Get-InstalledModule { @() }
        Mock Uninstall-Module {}
        $result = Remove-OldModuleVersion -Name 'Synthetic.Module' -KeepVersion '2.0.0' -Log (New-Object System.Text.StringBuilder) -Confirm:$false
        $result | Should -BeOfType 'System.Collections.Hashtable'
        $result.Removed | Should -Be 0
        $result.Warned | Should -Be 0
    }
}

Describe 'Pre-collection health checks' {
    BeforeEach {
        $config = [pscustomobject]@{
            AppId = '00000000-0000-0000-0000-000000000002'
            TenantId = '00000000-0000-0000-0000-000000000003'
            CertificateThumbprint = 'A' * 40
            PrimaryDomain = 'synthetic.onmicrosoft.com'
        }
        $now = [datetime]::Parse('2026-12-22T12:00:00Z').ToUniversalTime()
        $script:healthCert = [pscustomobject]@{ Thumbprint = $config.CertificateThumbprint; HasPrivateKey = $true; NotBefore = $now.AddDays(-1); NotAfter = $now.AddDays(90) }
        $find = { param($Id) $script:healthCert }
    }
    It 'validates configuration syntax without claiming cloud identity' {
        (Test-MegHealthIdentity $config).Status | Should -Be 'PASS'
        $config.AppId = 'not-a-guid'
        (Test-MegHealthIdentity $config).Status | Should -Be 'FAIL'
    }
    It 'rejects missing and empty identities and invalid thumbprints' {
        $config.TenantId = [guid]::Empty.ToString()
        (Test-MegHealthIdentity $config).Status | Should -Be 'FAIL'
        $config.TenantId = [guid]::NewGuid().ToString()
        $config.CertificateThumbprint = 'bad'
        (Test-MegHealthIdentity $config).Status | Should -Be 'FAIL'
        (Test-MegHealthIdentity $null).Status | Should -Be 'FAIL'
    }
    It 'reports valid certificate and private key association' {
        $rows = @(Get-MegCertificateHealth -Thumbprint $config.CertificateThumbprint -Now $now -FindCertificate $find)
        $rows.Count | Should -Be 3
        @($rows | Where-Object Status -ne 'PASS').Count | Should -Be 0
    }
    It 'warns on upcoming expiry and fails expired or future certificates' {
        $script:healthCert.NotAfter = $now.AddDays(15)
        (Get-MegCertificateHealth -Thumbprint $config.CertificateThumbprint -Now $now -FindCertificate $find | Where-Object Check -eq 'Certificate validity').Status | Should -Be 'WARN'
        $script:healthCert.NotAfter = $now
        (Get-MegCertificateHealth -Thumbprint $config.CertificateThumbprint -Now $now -FindCertificate $find | Where-Object Check -eq 'Certificate validity').Status | Should -Be 'FAIL'
        $script:healthCert.NotAfter = $now.AddDays(90)
        $script:healthCert.NotBefore = $now.AddDays(1)
        (Get-MegCertificateHealth -Thumbprint $config.CertificateThumbprint -Now $now -FindCertificate $find | Where-Object Check -eq 'Certificate validity').Status | Should -Be 'FAIL'
    }
    It 'fails missing private key and reports inaccessible certificate store as unverified' {
        $script:healthCert.HasPrivateKey = $false
        (Get-MegCertificateHealth -Thumbprint $config.CertificateThumbprint -Now $now -FindCertificate $find | Where-Object Check -eq 'Private key').Status | Should -Be 'FAIL'
        (Get-MegCertificateHealth -Thumbprint $config.CertificateThumbprint -FindCertificate { throw 'Synthetic inaccessible store' }).Status | Should -Be 'UNVERIFIED'
    }
    It 'fails absent or mismatched certificate' {
        (Get-MegCertificateHealth -Thumbprint $config.CertificateThumbprint -FindCertificate { $null }).Status | Should -Be 'FAIL'
        $script:healthCert.Thumbprint = 'B' * 40
        (Get-MegCertificateHealth -Thumbprint $config.CertificateThumbprint -FindCertificate $find).Status | Should -Be 'FAIL'
    }
    It 'preserves evidence and cleans up the unique write probe' {
        $dir = Join-Path $TestDrive 'health-output'
        New-Item -Path $dir -ItemType Directory | Out-Null
        $file = Join-Path $dir 'evidence.txt'
        Set-Content -LiteralPath $file -Value 'preserved'
        $rows = @(Get-MegOutputHealth -Path $dir)
        ($rows | Where-Object Check -eq 'Output directory').Status | Should -Be 'PASS'
        Get-Content -LiteralPath $file | Should -BeExactly 'preserved'
        @(Get-ChildItem -LiteralPath $dir -Force).Count | Should -Be 1
    }
    It 'does not create a missing output directory' {
        $dir = Join-Path $TestDrive 'missing-output'
        $rows = @(Get-MegOutputHealth -Path $dir)
        ($rows | Where-Object Check -eq 'Output directory').Status | Should -Be 'FAIL'
        ($rows | Where-Object Check -eq 'Disk space').Status | Should -Be 'UNVERIFIED'
        Test-Path -LiteralPath $dir | Should -BeFalse
    }
    It 'prioritizes failure then unverified then warning in overall status' {
        $rows = @(ConvertTo-MegHealthRow 'a' 'PASS' 'ok'; ConvertTo-MegHealthRow 'b' 'WARN' 'review')
        (Get-MegHealthSummary -Rows $rows).Overall | Should -Be 'WARN'
        $rows += ConvertTo-MegHealthRow 'c' 'UNVERIFIED' 'not checked'
        (Get-MegHealthSummary -Rows $rows).Overall | Should -Be 'UNVERIFIED'
        $rows += ConvertTo-MegHealthRow 'd' 'FAIL' 'missing'
        $summary = Get-MegHealthSummary -Rows $rows
        $summary.Overall | Should -Be 'FAIL'
        $summary.Pass | Should -Be 1
        $summary.Fail | Should -Be 1
        (Get-MegHealthSummary -Rows @()).Overall | Should -Be 'UNVERIFIED'
    }
    It 'does not mark incomplete permission reads as verified' {
        $report = [pscustomobject]@{ IdentityVerified = $true; Permissions = @(); ExchangeAdministrator = 'Unverified'; Status = 'NotVerified'; Verified = 0; Expected = 21; ExtraAssignments = @() }
        (Get-MegPermissionHealth $report).Status | Should -Be 'UNVERIFIED'
        $report.ExchangeAdministrator = 'Missing'
        (Get-MegPermissionHealth $report).Status | Should -Be 'FAIL'
        $report.ExchangeAdministrator = 'Assigned'
        $report.Status = 'Verified'
        $report.Verified = 21
        (Get-MegPermissionHealth $report).Status | Should -Be 'UNVERIFIED'
        $report | Add-Member -NotePropertyName AssignmentReadComplete -NotePropertyValue $true
        $report.Permissions = @(1..21 | ForEach-Object { [pscustomobject]@{ Manifest = 'Present'; Definition = 'Valid'; Consent = 'Granted' } })
        (Get-MegPermissionHealth $report).Status | Should -Be 'PASS'
        $report.ExtraAssignments = @(@{ role = 'extra' })
        (Get-MegPermissionHealth $report).Status | Should -Be 'WARN'
    }
    It 'extracts the existing 21 permission entries without running installer code' {
        $literal = $script:installerAst.Right.Find({ param($node) $node -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $false)
        $data = Get-MegHealthReadbackDefinition -InstallerText $literal.Value
        $data.Resources.Count | Should -Be 2
        $data.Resources[0].Permissions.Count | Should -Be 19
        $data.Resources[1].Permissions.Count | Should -Be 2
        $data.Definitions.Count | Should -Be 2
        $data.Definitions['Test-MegPermissionReadback'] | Should -Match 'Invoke-MgGraphRequest -Method GET'
    }
    It 'contains the dedicated health GUI controls' {
        $literal = $script:xamlAst.Right.Find({ param($node) $node -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $false)
        [xml]$layout = $literal.Value
        foreach ($name in 'btnHealthCheck','cbHealthCloud','gridHealthResults','txtHealthSummary') {
            $layout.SelectSingleNode("//*[@Name='$name']") | Should -Not -BeNullOrEmpty
        }
    }
}

Describe 'Collection report helpers' {
    It 'redacts credential-like diagnostic strings and flattens line breaks' {
        foreach ($secret in 'Authorization: Bearer synthetic', 'client_secret=synthetic', '-----BEGIN PRIVATE KEY-----') {
            Protect-MegReportText $secret | Should -BeExactly '[REDACTED]'
        }
        Protect-MegReportText "first`nsecond" | Should -BeExactly 'first second'
    }
    It 'counts nested output files and bytes without modifying them' {
        $dir = Join-Path $TestDrive 'report-output'
        $nested = Join-Path $dir 'nested'
        New-Item -ItemType Directory -Path $nested -Force | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $dir 'a.bin'), [byte[]]@(1,2,3))
        [IO.File]::WriteAllBytes((Join-Path $nested 'b.bin'), [byte[]]@(4,5))
        $result = Get-MegReportOutput -Path $dir
        $result.FileCount | Should -Be 2
        $result.Bytes | Should -Be 5
        $result.EnumerationComplete | Should -BeTrue
        [IO.File]::ReadAllBytes((Join-Path $dir 'a.bin')).Length | Should -Be 3
    }
    It 'marks inaccessible or missing output enumeration incomplete' {
        (Get-MegReportOutput -Path (Join-Path $TestDrive 'missing-report-output')).EnumerationComplete | Should -BeFalse
    }
    It 'writes valid JSON and escaped standalone HTML' {
        $dir = Join-Path $TestDrive 'report-html'
        New-Item -ItemType Directory -Path $dir | Out-Null
        $payload = [ordered]@{ CaseReference = '<script>alert(1)</script>'; Status = 'IncompleteOrErrors'; Completeness = 'Not independently verified' }
        Write-MegCollectionReport -Path $dir -Report $payload
        $json = Get-Content -LiteralPath (Join-Path $dir 'Collection_Summary.json') -Raw | ConvertFrom-Json
        $json.CaseReference | Should -BeExactly $payload.CaseReference
        $html = Get-Content -LiteralPath (Join-Path $dir 'Collection_Summary.html') -Raw
        $html | Should -Not -Match '<script>'
        $html | Should -Not -Match '(?i)<script\b'
        $pre = [regex]::Match($html, '(?s)<pre>(.*?)</pre>')
        $pre.Success | Should -BeTrue
        $decoded = [System.Net.WebUtility]::HtmlDecode($pre.Groups[1].Value) | ConvertFrom-Json
        $decoded.CaseReference | Should -BeExactly $payload.CaseReference
    }
    It 'refuses to overwrite existing report files' {
        $dir = Join-Path $TestDrive 'report-collision'
        New-Item -ItemType Directory -Path $dir | Out-Null
        $file = Join-Path $dir 'Collection_Summary.json'
        Set-Content -LiteralPath $file -Value 'original'
        { Write-MegCollectionReport -Path $dir -Report @{ Status = 'new' } } | Should -Throw
        Get-Content -LiteralPath $file | Should -BeExactly 'original'
    }
    It 'contains optional investigation metadata controls' {
        $literal = $script:xamlAst.Right.Find({ param($node) $node -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $false)
        [xml]$layout = $literal.Value
        foreach ($name in 'txtReportCase','txtReportExaminer') {
            $layout.SelectSingleNode("//*[@Name='$name']") | Should -Not -BeNullOrEmpty
        }
    }
}

Describe 'Branding and release documentation' {
    It 'contains an embedded window icon and version display controls' {
        $literal = $script:xamlAst.Right.Find({ param($node) $node -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $false)
        [xml]$layout = $literal.Value
        $layout.SelectSingleNode("//*[local-name()='Window.Icon']") | Should -Not -BeNullOrEmpty
        $layout.SelectSingleNode("//*[@Name='txtBrandVersion']") | Should -Not -BeNullOrEmpty
        $layout.SelectSingleNode("//*[@Name='txtAboutVersion']") | Should -Not -BeNullOrEmpty
        $layout.SelectSingleNode("//*[local-name()='TabItem' and @Header='About']") | Should -Not -BeNullOrEmpty
    }
    It 'uses the application version for generated collection report metadata' {
        $script:ast.Extent.Text | Should -Match 'ToolVersion = ''\$script:MegVersion'''
    }
    It 'includes the operational guides and upstream attribution' {
        $root = Split-Path $PSScriptRoot -Parent
        foreach ($relative in 'README.md','CHANGELOG.md','docs/QUICK-START.md','docs/USER-GUIDE.md','docs/TROUBLESHOOTING.md','docs/RELEASE-READINESS.md') {
            Test-Path -LiteralPath (Join-Path $root $relative) -PathType Leaf | Should -BeTrue
        }
        Get-Content -LiteralPath (Join-Path $root 'README.md') -Raw | Should -Match 'github.com/invictus-ir/Microsoft-Extractor-Suite'
    }
    It 'generates a multi-resolution ICO with valid PNG frame offsets' {
        $root = Split-Path $PSScriptRoot -Parent
        $icon = Join-Path $TestDrive 'meg-test.ico'
        & (Join-Path $root 'tools/New-MegIcon.ps1') -Path $icon
        $data = [IO.File]::ReadAllBytes($icon)
        [BitConverter]::ToUInt16($data,0) | Should -Be 0
        [BitConverter]::ToUInt16($data,2) | Should -Be 1
        $count = [BitConverter]::ToUInt16($data,4)
        $count | Should -Be 7
        for ($i = 0; $i -lt $count; $i++) {
            $entry = 6 + 16 * $i
            $length = [BitConverter]::ToUInt32($data,$entry + 8)
            $offset = [BitConverter]::ToUInt32($data,$entry + 12)
            $offset | Should -BeGreaterOrEqual (6 + 16 * $count)
            ($offset + $length) | Should -BeLessOrEqual $data.Length
            [BitConverter]::ToString($data,[int]$offset,8) | Should -BeExactly '89-50-4E-47-0D-0A-1A-0A'
        }
    }
}

Describe 'Final GUI refinements' {
    BeforeAll {
        $literal = $script:xamlAst.Right.Find({ param($node) $node -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $false)
        [xml]$script:refinedLayout = $literal.Value
    }
    It 'keeps About last and preserves the validation controls within an expander' {
        $tabs = @($script:refinedLayout.SelectNodes("//*[local-name()='TabControl' and @Name='tabMain']/*[local-name()='TabItem']"))
        $tabs.Count | Should -Be 7
        $tabs[-1].Header | Should -BeExactly 'About'
        $panel = $script:refinedLayout.SelectSingleNode("//*[local-name()='Expander' and @Name='expValidation']")
        $panel | Should -Not -BeNullOrEmpty
        $panel.SelectSingleNode(".//*[@Name='txtErrors']") | Should -Not -BeNullOrEmpty
        $panel.SelectSingleNode(".//*[@Name='txtWarnings']") | Should -Not -BeNullOrEmpty
    }
    It 'defines distinct health status colors without removing status text' {
        $grid = $script:refinedLayout.SelectSingleNode("//*[@Name='gridHealthResults']")
        $triggers = @($grid.SelectNodes(".//*[local-name()='DataTrigger']"))
        $triggers.Count | Should -Be 4
        foreach ($status in 'PASS','WARN','FAIL','UNVERIFIED') {
            $grid.SelectSingleNode(".//*[local-name()='DataTrigger' and @Value='$status']") | Should -Not -BeNullOrEmpty
        }
    }
    It 'retains the setup diagnostics and exposes a read-only module table' {
        $grid = $script:refinedLayout.SelectSingleNode("//*[@Name='gridSetupStatus']")
        $grid.IsReadOnly | Should -BeExactly 'True'
        @($grid.SelectNodes(".//*[local-name()='DataGridTextColumn']")).Count | Should -Be 5
        $script:refinedLayout.SelectSingleNode("//*[@Name='txtSetupCommands']") | Should -Not -BeNullOrEmpty
    }
    It 'does not imply an installed module is current when gallery lookup fails' {
        $row = ConvertTo-MegModuleStatusRow -Status @{Name='Microsoft.Graph'; HighestInstalled='2.42.0'; Scope='AllUsers'; Status='GalleryUnreachable'; Latest=$null}
        $row.Installed | Should -BeExactly '2.42.0'
        $row.Scope | Should -BeExactly 'AllUsers'
        $row.Latest | Should -BeExactly 'Unknown'
        $row.Status | Should -BeExactly 'Gallery unreachable'
    }
    It 'distinguishes missing modules from available updates' {
        $missing = ConvertTo-MegModuleStatusRow -Status @{Name='Microsoft.Graph.Beta'; Status='NotInstalled'}
        $missing.Installed | Should -BeExactly 'Not detected'
        $missing.Status | Should -BeExactly 'Not detected'
        $update = ConvertTo-MegModuleStatusRow -Status @{Name='Example'; HighestInstalled='1.0'; Latest='2.0'; Status='UpdateAvailable'}
        $update.Latest | Should -BeExactly '2.0'
        $update.Status | Should -BeExactly 'Update available'
    }
}


Describe 'Phase 2 collection accuracy' {
    It 'does not expose the non-exported product license command' {
        $script:ast.Extent.Text | Should -Not -Match 'Get-ProductLicenses'
    }
    It 'retains the verified comma-separated format for upstream EXO splitters' {
        foreach ($name in 'Get-MailboxRules','Get-MailboxPermissions','Get-MessageTraceLog') {
            $script:ast.Extent.Text | Should -Match ("'" + $name + "'\s*=\s*'CommaString'")
        }
        Format-CommaString @('alice@example.com','bob@example.com') | Should -Be "'alice@example.com,bob@example.com'"
    }
    It 'binds email options as actual switches' {
        $controls = @{
            txtEmailInternetMessageId = @{Text = 'abc@example.com'}
            txtEmailInputFile = @{Text = ''}
            cbEmailAttachment = @{IsChecked = $true}
            cbEmailDownloadDuplicates = @{IsChecked = $true}
        }
        function Read-SyntheticEmail { param([string]$InternetMessageId,[switch]$Attachment,[switch]$DownloadDuplicates) "$Attachment|$DownloadDuplicates" }
        & ([scriptblock]::Create('Read-SyntheticEmail' + (Get-CmdletOwnFlag -Cmdlet 'Get-Email'))) | Should -Be 'True|True'
        $controls.cbEmailAttachment.IsChecked = $false
        $controls.cbEmailDownloadDuplicates.IsChecked = $false
        & ([scriptblock]::Create('Read-SyntheticEmail' + (Get-CmdletOwnFlag -Cmdlet 'Get-Email'))) | Should -Be 'False|False'
    }
    It 'emits the download switch only for Yes' {
        $controls = @{
            txtMailItemsIp = @{Text = ''}
            txtMailItemsSessions = @{Text = ''}
            cmbMailItemsDownload = @{SelectedItem = @{Content = 'Yes'}}
        }
        (Get-CmdletOwnFlag -Cmdlet 'Get-MessageIDs').Trim() | Should -Be '-Download'
        foreach ($choice in 'No','') {
            $controls.cmbMailItemsDownload.SelectedItem.Content = $choice
            (Get-CmdletOwnFlag -Cmdlet 'Get-MessageIDs') | Should -BeNullOrEmpty
        }
    }
    It 'converts relative UAL dates to UTC before appending Z' {
        $script:ast.Extent.Text | Should -Match '\(Get-Date\)\.ToUniversalTime\(\)\.AddDays\(-365\)'
        $script:ast.Extent.Text | Should -Match '\(Get-Date\)\.ToUniversalTime\(\)\.AddDays\(-\$n\)'
    }
    It 'sets the Graph file threshold to 250000' {
        $script:ast.Extent.Text | Should -Match 'Name="txtUalMaxEvents"[^>]*Text="250000"'
    }
    It 'routes limited Quick UAL through EXO and retains full Graph UAL' {
        $script:ast.Extent.Text | Should -Match 'Get-QuickUALOperations -Operations .* -MaxResults \$quickMax'
        $script:ast.Extent.Text | Should -Match 'if \(\$graphUal\)'
        $script:ast.Extent.Text | Should -Match 'Add-WrappedCmdlet -Sb \$exoSb -PreviewSb \$exoPreviewSb -Label ''Quick UAL'
        $script:ast.Extent.Text | Should -Match 'Quick UAL does not support Graph IP'
    }
}


Describe 'Phase 2.3 UAL parameter coverage' {
    It 'accepts invariant decimal minutes and rejects unsafe or too-small intervals' {
        ConvertTo-MegUalInterval '0.5' | Should -BeExactly '0.5'
        ConvertTo-MegUalInterval '60' | Should -BeExactly '60'
        foreach ($bad in '0','0.01','-1','1,5','1.00:00:00','1; Get-Date','999999999') {
            { ConvertTo-MegUalInterval $bad } | Should -Throw
        }
    }
    It 'enforces result limit boundaries' {
        ConvertTo-MegUalResultLimit '1' | Should -BeExactly '1'
        ConvertTo-MegUalResultLimit '5000' | Should -BeExactly '5000'
        foreach ($bad in '0','5001','1.5','-2','') {
            { ConvertTo-MegUalResultLimit $bad } | Should -Throw
        }
    }
    It 'formats selected dates as UTC and includes the selected end day' {
        $now = [datetime]::new(2026,12,24,12,0,0,[DateTimeKind]::Utc)
        Get-MegUalUtcDay -Day ([datetime]'2026-12-01') | Should -BeExactly '2026-12-01T00:00:00Z'
        Get-MegUalUtcDay -Day ([datetime]'2026-12-02') -End -Now $now | Should -BeExactly '2026-12-02T23:59:59Z'
        Get-MegUalUtcDay -Day ([datetime]'2026-12-24') -End -Now $now | Should -BeExactly '2026-12-24T12:00:00Z'
        { Get-MegUalUtcDay -Day ([datetime]'2026-12-25') -End -Now $now } | Should -Throw
    }
    It 'generates safe common date arguments and preserves upstream defaults when blank' {
        Get-MegUalDateTail -Range $null | Should -BeNullOrEmpty
        $range = @{Start='2026-12-01T00:00:00Z'; End='2026-12-02T23:59:59Z'; IsExpr=$false}
        Get-MegUalDateTail -Range $range | Should -BeExactly " -StartDate '2026-12-01T00:00:00Z' -EndDate '2026-12-02T23:59:59Z'"
    }
    It 'generates Graph audit-only switch and preserves split-file settings' {
        $controls = @{
            txtUalIp=@{Text=''}; txtUalRecordType=@{Text=''}; txtUalObjectId=@{Text=''}
            txtUalService=@{Text=''}; txtUalKeyword=@{Text=''}
            txtUalMaxEvents=@{Text='250000'}; cbUalSplitFiles=@{IsChecked=$true}
            cbUalUseV1=@{IsChecked=$false}; cbUalAuditDataOnly=@{IsChecked=$true}
        }
        $actual = Get-UalOptionFlag
        $actual | Should -Match ' -MaxEventsPerFile 250000'
        $actual | Should -Match ' -SplitFiles'
        $actual | Should -Match ' -AuditDataOnly'
        $controls.cbUalAuditDataOnly.IsChecked = $false
        $controls.cbUalSplitFiles.IsChecked = $false
        (Get-UalOptionFlag) | Should -BeNullOrEmpty
    }
    It 'routes classic UAL through the shared date helper' {
        $script:ast.Extent.Text | Should -Match 'if \(\$cmd -eq ''Get-UAL''\) \{ Get-MegUalDateTail'
    }
    It 'supports resume without dates and rejects conflicting scope controls' {
        $script:ast.Extent.Text | Should -Match 'Graph UAL resume: clear dates'
        $script:ast.Extent.Text | Should -Match ' -SearchId \$\(Format-MegLiteral \$searchId\)'
        $script:ast.Extent.Text | Should -Match 'if \(\$graphResume\)'
        $script:ast.Extent.Text | Should -Not -Match ' -SkipDownload'
    }
}


Describe 'Phase 2.4 existing collection parameters' {
    It 'emits optional OAuth collection switches independently' {
        $controls = @{cbOAuthDelegated=@{IsChecked=$false};cbOAuthApplication=@{IsChecked=$false}}
        Get-CmdletOwnFlag -Cmdlet 'Get-OAuthPermissionsGraph' | Should -BeNullOrEmpty
        $controls.cbOAuthDelegated.IsChecked = $true
        (Get-CmdletOwnFlag -Cmdlet 'Get-OAuthPermissionsGraph').Trim() | Should -BeExactly '-DelegatedPermissions'
        $controls.cbOAuthApplication.IsChecked = $true
        (Get-CmdletOwnFlag -Cmdlet 'Get-OAuthPermissionsGraph').Trim() | Should -BeExactly '-DelegatedPermissions -ApplicationPermissions'
        $controls.cbOAuthDelegated.IsChecked = $false
        (Get-CmdletOwnFlag -Cmdlet 'Get-OAuthPermissionsGraph').Trim() | Should -BeExactly '-ApplicationPermissions'
    }
    It 'emits email output independently of global format' {
        $controls = @{
            txtEmailInternetMessageId=@{Text='abc@example.com'};txtEmailInputFile=@{Text=''}
            cbEmailAttachment=@{IsChecked=$false};cbEmailDownloadDuplicates=@{IsChecked=$false}
            cmbEmailOutput=@{SelectedItem=@{Content='txt'}}
        }
        Get-CmdletOwnFlag -Cmdlet 'Get-Email' | Should -Match " -Output 'txt'"
        $controls.cmbEmailOutput.SelectedItem.Content='eml'
        Get-CmdletOwnFlag -Cmdlet 'Get-Email' | Should -Match " -Output 'eml'"
        { Get-MegSelectedOutputFlag -Value 'CSV' -Allowed @('eml','txt') } | Should -Throw
    }
    It 'uses Yes or No output for both mail item commands, distinct from Download' {
        $controls = @{
            txtMailItemsIp=@{Text=''};txtMailItemsSessions=@{Text=''}
            cmbMailItemsOutput=@{SelectedItem=@{Content='No'}}
            cmbMailItemsDownload=@{SelectedItem=@{Content='Yes'}}
        }
        (Get-CmdletOwnFlag -Cmdlet 'Get-Sessions').Trim() | Should -BeExactly "-Output 'No'"
        (Get-CmdletOwnFlag -Cmdlet 'Get-MessageIDs').Trim() | Should -BeExactly "-Output 'No' -Download"
        $controls.cmbMailItemsOutput.SelectedItem.Content='Yes'
        (Get-CmdletOwnFlag -Cmdlet 'Get-Sessions').Trim() | Should -BeExactly "-Output 'Yes'"
    }
    It 'emits inclusive UTC day ranges and rejects reversed or future dates' {
        $now=[datetime]::new(2026,12,24,12,0,0,[DateTimeKind]::Utc)
        Get-MegCollectionDateTail -Start ([datetime]'2026-12-01') -End ([datetime]'2026-12-02') -Now $now | Should -BeExactly " -StartDate '2026-12-01T00:00:00Z' -EndDate '2026-12-02T23:59:59Z'"
        { Get-MegCollectionDateTail -Start ([datetime]'2026-12-02') -End ([datetime]'2026-12-01') -Now $now } | Should -Throw
        { Get-MegCollectionDateTail -Start ([datetime]'2026-12-24') -End ([datetime]'2026-12-25') -Now $now } | Should -Throw
    }
    It 'emits independent decimal audit intervals and omits blank defaults' {
        $controls=@{txtAdminAuditInterval=@{Text='0.5'};txtMailboxAuditInterval=@{Text='60'}}
        (Get-CmdletOwnFlag -Cmdlet 'Get-AdminAuditLog').Trim() | Should -BeExactly '-Interval 0.5'
        (Get-CmdletOwnFlag -Cmdlet 'Get-MailboxAuditLog').Trim() | Should -BeExactly '-Interval 60'
        $controls.txtAdminAuditInterval.Text=''
        Get-CmdletOwnFlag -Cmdlet 'Get-AdminAuditLog' | Should -BeNullOrEmpty
        $controls.txtMailboxAuditInterval.Text='1.00:00:00'
        { Get-CmdletOwnFlag -Cmdlet 'Get-MailboxAuditLog' } | Should -Throw
    }
    It 'maps Show-MailboxRules to scoped comma-separated users and logging' {
        $script:ast.Extent.Text | Should -Match "'Show-MailboxRules'\s*=\s*'CommaString'"
        $script:ast.Extent.Text | Should -Match "'Show-MailboxRules'\s*=\s*@\('UserIds','LogLevel'\)"
    }
    It 'restricts Entra outputs and mailbox audit JSONL to upstream-supported values' {
        $script:ast.Extent.Text | Should -Match "'Get-GraphEntraAuditLogs'\s*=\s*@\('Encoding','LogLevel','Output','MergeOutput','UserIds'\)"
        $script:ast.Extent.Text | Should -Match "'Get-GraphEntraAuditLogs'\s*=\s*@\('CSV','JSONL'\)"
        $script:ast.Extent.Text | Should -Match "'Get-GraphEntraSignInLogs'\s*=\s*@\('CSV','JSONL'\)"
        $script:ast.Extent.Text | Should -Match "'Get-MailboxAuditLog'\s*=\s*@\('JSONL'\)"
    }
    It 'requires both mail item dates and routes independent date scopes' {
        $script:ast.Extent.Text | Should -Match 'Mail Items Accessed: both start and end dates are required'
        $script:ast.Extent.Text | Should -Match 'Exchange audit logs: enter both dates or leave both blank'
        $script:ast.Extent.Text | Should -Match 'Get-MessageIDs does not accept UserIds'
        $script:ast.Extent.Text | Should -Match '5000 records per search'
    }
}


Describe 'Phase 2.5 additional compatible commands' {
    It 'exposes license compatibility in the existing Graph command map' {
        $script:ast.Extent.Text | Should -Match "cbLicenseCompatibility\s*=\s*'Get-LicenseCompatibility'"
        $script:ast.Extent.Text | Should -Match "'Get-LicenseCompatibility'\s*=\s*@\('LogLevel'\)"
        $script:ast.Extent.Text | Should -Match 'Name="cbLicenseCompatibility"'
    }
    It 'does not map commands requiring unsupported authentication or legacy cloud APIs' {
        foreach ($name in 'Get-EntraApplicationsForSpecificUsers','Get-ActivityLogs','Get-DirectoryActivityLogs','Get-MailboxAuditLogLegacy') {
            $script:ast.Extent.Text | Should -Not -Match ("(?m)^\s*cb\w+\s*=\s*'" + $name + "'")
        }
    }
    It 'warns that license compatibility is informational rather than evidence of access' {
        $script:ast.Extent.Text | Should -Match 'upstream SKU and service-plan heuristics do not establish actual per-user entitlements'
    }
}


Describe 'Phase 2.6 compatibility scan integration' {
    It 'parses the standalone compatibility checker without errors' {
        $path=Join-Path $PSScriptRoot 'Invoke-MesCompatibility.ps1'
        $tokens=$null;$errors=$null
        $null=[System.Management.Automation.Language.Parser]::ParseFile($path,[ref]$tokens,[ref]$errors)
        $errors.Count | Should -Be 0
    }
    It 'does not import MES or invoke generated command strings' {
        $source=Get-Content (Join-Path $PSScriptRoot 'Invoke-MesCompatibility.ps1') -Raw
        $source | Should -Not -Match '(?im)^\s*Import-Module\b'
        $source | Should -Not -Match '(?im)^\s*Invoke-Expression\b'
        $source | Should -Match 'SafeGetValue'
        $source | Should -Match 'Get-CommandText'
    }
    It 'pins upstream source and preserves the existing CI permission policy' {
        $workflow=Get-Content (Join-Path (Split-Path $PSScriptRoot -Parent) '.github/workflows/build.yml') -Raw
        $workflow | Should -Match 'ref: 4bab62ca0bc0715b8fe304d08c172eeaf49127dd'
        $workflow | Should -Match 'Invoke-MesCompatibility.ps1'
        $workflow | Should -Match '(?m)^permissions:\s*\r?\n\s+contents: read'
    }
}
