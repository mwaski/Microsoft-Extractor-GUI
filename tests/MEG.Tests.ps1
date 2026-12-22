BeforeAll {
    $sourcePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Microsoft_Extractor_GUI.ps1'
    $tokens = $null
    $script:parseErrors = $null
    $script:ast = [System.Management.Automation.Language.Parser]::ParseFile($sourcePath, [ref]$tokens, [ref]$script:parseErrors)
    if ($script:parseErrors.Count) { throw ($script:parseErrors | Out-String) }

    # Import only explicitly reviewed, offline helper definitions. Never dot-source
    # the application, which starts WPF and has tenant-management capabilities.
    $helpers = 'Split-MultiValue','Format-InternetMessageId','Format-CommaString','Format-PsArray','Get-TenantConfigs','Add-WrappedCmdlet','Wrap-WithStaging'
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
        Format-CommaString @('alice','bob') | Should -Be '"alice,bob"'
    }

    It 'formats array parameters' {
        Format-PsArray @('alice','bob') | Should -Be '"alice","bob"'
    }
}

Describe 'Offline tenant discovery' {
    It 'returns no tenants when the root does not exist' {
        @(Get-TenantConfigs (Join-Path $TestDrive 'missing')).Count | Should -Be 0
    }

    It 'reads a complete config and identifies missing fields' {
        $dir = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'complete/Config') -Force
        '{"AppId":"fake-app","TenantId":"fake-tenant","CertificateThumbprint":"fake-thumbprint","PrimaryDomain":"example.invalid"}' |
            Set-Content (Join-Path $dir.FullName 'm365Config.json')
        $partial = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'partial/Config') -Force
        '{"AppId":"fake-app"}' | Set-Content (Join-Path $partial.FullName 'm365Config.json')
        $result = @(Get-TenantConfigs $TestDrive)
        ($result | Where-Object FolderName -eq 'complete').MissingFields.Count | Should -Be 0
        ($result | Where-Object FolderName -eq 'partial').MissingFields | Should -Contain 'TenantId'
    }

    It 'reports malformed JSON rather than silently ignoring it' {
        $dir = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'broken/Config') -Force
        '{not-json' | Set-Content (Join-Path $dir.FullName 'm365Config.json')
        $result = Get-TenantConfigs $TestDrive | Where-Object FolderName -eq 'broken'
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
        $generated = Wrap-WithStaging -Body $body -Phase Graph -RunStamp $stamp
        { & ([scriptblock]::Create($generated)) } | Should -Throw '*Collection phase incomplete*'
        $script:megTestCollected | Should -BeFalse
        $script:m365Failures | Should -Contain 'Phase initialization or cleanup'
    }

    It 'preserves both files when a destination collision occurs' {
        $final = Join-Path $output "$stamp\Graph"
        New-Item -ItemType Directory -Path $final -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $final 'evidence.txt') -Value 'original'
        $body = "Set-Content -LiteralPath 'evidence.txt' -Value 'new evidence'" + [Environment]::NewLine
        $generated = Wrap-WithStaging -Body $body -Phase Graph -RunStamp $stamp
        { & ([scriptblock]::Create($generated)) } | Should -Throw '*Collection phase incomplete*'
        (Get-Content -LiteralPath (Join-Path $final 'evidence.txt')) | Should -BeExactly 'original'
        (Get-Content -LiteralPath (Join-Path $tenant "_staging\${stamp}_Graph\evidence.txt")) | Should -BeExactly 'new evidence'
        $script:m365Failures | Should -Contain 'Evidence transfer failed'
    }

    It 'reports incomplete collection while retaining successfully collected output' {
        $sb = New-Object System.Text.StringBuilder
        Add-WrappedCmdlet -Sb $sb -Label 'failed command' -Line 'Write-Error "synthetic failure"'
        Add-WrappedCmdlet -Sb $sb -Label 'successful command' -Line 'Set-Content -LiteralPath "evidence.txt" -Value "collected"'
        $generated = Wrap-WithStaging -Body $sb.ToString() -Phase Exo -RunStamp $stamp
        { & ([scriptblock]::Create($generated)) } | Should -Throw '*Collection phase incomplete*'
        $script:m365Failures | Should -Contain 'failed command'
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
