$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$source = Join-Path $root 'Microsoft_Extractor_GUI.ps1'
$reports = Join-Path $root 'test-results'
New-Item -Path $reports -ItemType Directory -Force | Out-Null

Import-Module PSScriptAnalyzer -RequiredVersion 1.24.0 -Force
Import-Module Pester -RequiredVersion 5.7.1 -Force

# Analyze the main script and the embedded installer separately. The installer
# is a literal string, so analyzing the outer script alone cannot inspect it.
$tokens = $null
$errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($source, [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw ($errors | Out-String) }
$assignment = $ast.Find({
    param($node)
    $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and
    $node.Left.Extent.Text -eq '$installerScriptText'
}, $false)
if (-not $assignment) { throw 'Embedded installer not found.' }
$literal = $assignment.Right.Find({
    param($node)
    $node -is [System.Management.Automation.Language.StringConstantExpressionAst]
}, $false)
if (-not $literal) { throw 'Embedded installer must be a literal.' }

$findings = @(
    Invoke-ScriptAnalyzer -Path $source | Select-Object @{n='Target';e={'GUI'}}, RuleName, Severity, Line, Column, Message
    Invoke-ScriptAnalyzer -ScriptDefinition $literal.Value | Select-Object @{n='Target';e={'Installer'}}, RuleName, Severity, Line, Column, Message
)
ConvertTo-Json -InputObject $findings -Depth 5 | Set-Content (Join-Path $reports 'PSScriptAnalyzer.json') -Encoding UTF8
$findings | Format-Table Target, Severity, RuleName, Line, Message -Wrap | Out-String | Write-Host

# Existing warnings are visible, not suppressed. Error-level findings block
# compilation; warning remediation is deliberately a separate code-review task.
$blocking = @($findings | Where-Object Severity -eq 'Error')

$config = New-PesterConfiguration
$config.Run.Path = Join-Path $PSScriptRoot 'MEG.Tests.ps1'
$config.Run.PassThru = $true
$config.Output.Verbosity = 'Detailed'
$config.TestResult.Enabled = $true
$config.TestResult.OutputPath = Join-Path $reports 'Pester.xml'
$config.TestResult.OutputFormat = 'NUnitXml'
$result = Invoke-Pester -Configuration $config
if ($result.Result -ne 'Passed' -or $result.TotalCount -lt 1 -or $blocking.Count -gt 0) {
    throw "Quality gate failed: $($result.FailedCount) failed tests; $($blocking.Count) analyzer errors."
}
