<#
.SYNOPSIS
Offline MES source-contract compatibility report. Never imports MES or executes a generated command.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$MesSource,
    [string]$GuiSource = (Join-Path (Split-Path $PSScriptRoot -Parent) 'Microsoft_Extractor_GUI.ps1'),
    [string]$ReportPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'test-results/MES-Compatibility.json'),
    [string]$BaselinePath,
    [switch]$Strict
)
$ErrorActionPreference = 'Stop'

function Read-MegAst {
    param([string]$Path)
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path,[ref]$tokens,[ref]$errors)
    if ($errors.Count) { throw "Parse failure: $Path" }
    $ast
}

$manifest = Import-PowerShellDataFile -LiteralPath (Join-Path $MesSource 'Microsoft-Extractor-Suite.psd1')
$exported = @($manifest.FunctionsToExport)
if (-not $exported.Count -or $exported -contains '*') { throw 'Expected explicit MES export list.' }
$contracts = @{}
foreach ($relativePath in $manifest.NestedModules) {
    $path = Join-Path $MesSource $relativePath
    $upAst = Read-MegAst $path
    foreach ($fn in $upAst.FindAll({param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst]}, $false)) {
        if ($exported -notcontains $fn.Name) { continue }
        if ($contracts.ContainsKey($fn.Name)) { throw "Duplicate exported definition: $($fn.Name)" }
        $params = @{}
        foreach ($p in $fn.Body.ParamBlock.Parameters) {
            $mandatory = $false
            $sets = @()
            $range = @()
            foreach ($a in $p.Attributes) {
                if ($a -isnot [System.Management.Automation.Language.AttributeAst]) { continue }
                switch ($a.TypeName.Name) {
                    'Parameter' {
                        foreach ($n in $a.NamedArguments) {
                            if ($n.ArgumentName -eq 'Mandatory' -and ($n.ExpressionOmitted -or $n.Argument.Extent.Text -eq '$true')) { $mandatory = $true }
                        }
                    }
                    'ValidateSet' { $sets = @($a.PositionalArguments | ForEach-Object { $_.SafeGetValue() }) }
                    'ValidateRange' { $range = @($a.PositionalArguments | ForEach-Object { $_.SafeGetValue() }) }
                }
            }
            $params[$p.Name.VariablePath.UserPath] = [ordered]@{
                Type = $p.StaticType.FullName
                Mandatory = $mandatory
                ValidateSet = $sets
                ValidateRange = $range
                Default = if ($p.DefaultValue) { $p.DefaultValue.Extent.Text } else { $null }
            }
        }
        $contracts[$fn.Name] = $params
    }
}
$gui = Read-MegAst $GuiSource
# Only explicitly named, reviewed GUI command-generation helpers are loaded.
# Neither the application nor the upstream module is dot-sourced.
$helpers = 'Split-MultiValue','Format-InternetMessageId','Format-CommaString','Format-PsArray','Format-MegLiteral','ConvertTo-MegPositiveInteger','ConvertTo-MegUalInterval','ConvertTo-MegUalResultLimit','Get-MegUalDateTail','Get-MegUalUtcDay','Get-MegSelectedOutputFlag','Get-MegCollectionDateTail','Get-GlobalFlag','Get-CmdletOwnFlag','Get-UalOptionFlag','Get-SelectedCommand','Test-CmdletPrerequisite','Protect-MegReportText','Add-WrappedCmdlet','Get-CommandText'
foreach ($name in $helpers) {
    $nodes = @($gui.FindAll({param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name}, $false))
    if ($nodes.Count -ne 1) { throw "Expected one GUI helper: $name" }
    . ([scriptblock]::Create($nodes[0].Extent.Text))
}
foreach ($name in 'exoCommands','graphCommands','script:cmdletCapabilities','script:cmdletUserIdsFormat','script:cmdletUnsupportedOutputs') {
    $nodes = @($gui.FindAll({param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq ('$'+$name)}, $false))
    if ($nodes.Count -ne 1) { throw "Expected one map: $name" }
    # Only literal map statements in the reviewed source.
    . ([scriptblock]::Create($nodes[0].Extent.Text))
}
$expected = @(@($exoCommands.Values) + @($graphCommands.Values) + @('Get-UALGraph','Get-QuickUALOperations') | Sort-Object -Unique)
$findings = [System.Collections.Generic.List[object]]::new()
$observed = @{}
$scenarios = [System.Collections.Generic.List[object]]::new()
function Add-Finding {
    param($Code,$Command,$Parameter,$Detail)
    $findings.Add([pscustomobject]@{Code=$Code;Command=$Command;Parameter=$Parameter;Detail=$Detail})
}
function New-MegControls {
    $result = @{}
    # Every referenced control has a neutral mock, not a WPF object.
    foreach ($m in [regex]::Matches($gui.Extent.Text,'\$controls\.(\w+)')) {
        $result[$m.Groups[1].Value] = @{Text='';IsChecked=$false;SelectedItem=@{Content=''};SelectedDate=$null}
    }
    foreach ($key in @($exoCommands.Keys)+@($graphCommands.Keys)) {
        $result[$key]=@{IsChecked=$true}
    }
    foreach ($key in 'txtAppId','txtTenantId','txtThumbprint','txtDomain','txtOutputDir') { $result[$key].Text='synthetic-offline' }
    $result.txtGlobalUserId.Text='one@example.invalid,two@example.invalid'
    $result.txtEmailInternetMessageId.Text='<sample@example.invalid>'
    $result.txtEmailInputFile.Text='sample.txt'
    $result.txtMailItemsIp.Text='192.0.2.1'
    $result.txtMailItemsSessions.Text='sample-session'
    $result.txtUalIp.Text='192.0.2.1,192.0.2.2'
    $result.txtUalService.Text='Exchange'
    $result.txtUalKeyword.Text='sample'
    $result.txtUalRecordType.Text='ExchangeItem'
    $result.txtUalObjectId.Text='sample'
    $result.txtUalOperations.Text='MailItemsAccessed'
    $result.txtUalSearchName.Text='offline'
    $result.txtUalMaxEvents.Text='250000'
    $result.txtQuickUalMaxResults.Text='5000'
    $result.txtUalClassicRecordType.Text='ExchangeItem'
    $result.txtUalClassicOperation.Text='MailItemsAccessed'
    $result.txtUalClassicIp.Text='192.0.2.1'
    $result.txtUalClassicObjectIds.Text='sample'
    $result.txtUalClassicInterval.Text='0.5'
    $result.txtUalClassicTargetEvents.Text='3000'
    $result.txtAdminAuditInterval.Text='60'
    $result.txtMailboxAuditInterval.Text='60'
    $result.txtEntraEventTypes.Text='interactiveUser,nonInteractiveUser'
    $result.txtSecAlertId.Text='sample'
    $result.txtSecAlertDaysBack.Text='7'
    $result.txtSecAlertFilter.Text='sample'
    foreach ($key in 'dpUalStart','dpMailItemsStart','dpAuditLogsStart') { $result[$key].SelectedDate=[datetime]'2025-01-01' }
    foreach ($key in 'dpUalEnd','dpMailItemsEnd','dpAuditLogsEnd') { $result[$key].SelectedDate=[datetime]'2025-01-02' }
    foreach ($key in 'cbGlobalMergeOutput','cbUalSplitFiles','cbUalUseV1','cbUalClassicAuditDataOnly','cbOAuthDelegated','cbOAuthApplication','cbEmailAttachment','cbEmailDownloadDuplicates','cbEntraAuditAll','cbMfaIncludePhone','cbRolesIncludeEmpty') { $result[$key].IsChecked=$true }
    $result.cmbGlobalEncoding.SelectedItem.Content='UTF8'
    $result.cmbGlobalLogLevel.SelectedItem.Content='Standard'
    $result.cmbUalClassicGroup.SelectedItem.Content='Exchange'
    $result.cmbEmailOutput.SelectedItem.Content='eml'
    $result.cmbMailItemsOutput.SelectedItem.Content='Yes'
    $result.cmbMailItemsDownload.SelectedItem.Content='Yes'
    $result.cmbSecScoreCategory.SelectedItem.Content='Identity'
    $result.cmbSecScoreService.SelectedItem.Content='Exchange'
    $result.cmbSecScoreStatus.SelectedItem.Content='AtRisk'
    $result
}
function Test-MegPreview {
    param([string]$Preview,[string]$Scenario)
    $t=$null;$e=$null
    $previewAst=[System.Management.Automation.Language.Parser]::ParseInput($Preview,[ref]$t,[ref]$e)
    if ($e.Count) { Add-Finding 'PreviewParse' $Scenario '' 'Generated preview does not parse'; return }
    foreach ($cmd in $previewAst.FindAll({param($n) $n -is [System.Management.Automation.Language.CommandAst]},$true)) {
        $name=$cmd.GetCommandName()
        if ($expected -notcontains $name) { continue }
        if (-not $observed.ContainsKey($name)) { $observed[$name]=@{} }
        if (-not $contracts.ContainsKey($name)) { continue }
        $contract=$contracts[$name]
        $seen=@{}
        $elements=$cmd.CommandElements
        for ($i=1;$i -lt $elements.Count;$i++) {
            $el=$elements[$i]
            if ($el -isnot [System.Management.Automation.Language.CommandParameterAst]) { continue }
            $parameter=$el.ParameterName
            $argument=$el.Argument
            if (-not $argument -and $i+1 -lt $elements.Count -and $elements[$i+1] -isnot [System.Management.Automation.Language.CommandParameterAst]) { $i++;$argument=$elements[$i] }
            if ($seen.ContainsKey($parameter)) { Add-Finding 'DuplicateParameter' $name $parameter $Scenario }
            $seen[$parameter]=$true
            $observed[$name][$parameter]=$true
            if (-not $contract.ContainsKey($parameter)) { Add-Finding 'UnknownParameter' $name $parameter $Scenario; continue }
            $meta=$contract[$parameter]
            if ($meta.Type -eq 'System.Management.Automation.SwitchParameter') {
                if ($argument -and -not $el.Argument) { Add-Finding 'SwitchValue' $name $parameter $Scenario }
                continue
            }
            if (-not $argument) { Add-Finding 'MissingValue' $name $parameter $Scenario; continue }
            # Never evaluate generated expressions. Only AST-safe literal values.
            try { $value=$argument.SafeGetValue() } catch { continue }
            if ($meta.Type -eq 'System.String' -and $value -is [array]) { Add-Finding 'ArrayToScalar' $name $parameter $Scenario }
            if ($meta.Type -in 'System.Int32','System.Int64','System.Decimal','System.Double') {
                try { $null=[decimal]$value } catch { Add-Finding 'NumericType' $name $parameter $Scenario }
            }
            if ($meta.ValidateSet.Count) {
                foreach ($v in @($value)) { if ($meta.ValidateSet -notcontains $v) { Add-Finding 'ValidateSet' $name $parameter "$Scenario : $v" } }
            }
            if ($meta.ValidateRange.Count -eq 2) {
                try { if ([decimal]$value -lt [decimal]$meta.ValidateRange[0] -or [decimal]$value -gt [decimal]$meta.ValidateRange[1]) { Add-Finding 'ValidateRange' $name $parameter $Scenario } } catch { Add-Finding 'RangeType' $name $parameter $Scenario }
            }
        }
        foreach ($p in $contract.Keys) { if ($contract[$p].Mandatory -and -not $seen.ContainsKey($p)) { Add-Finding 'MissingMandatory' $name $p $Scenario } }
    }
}
foreach ($format in 'CSV','JSON','JSONL','SOF-ELK','') {
    $controls=New-MegControls
    $controls.cmbGlobalOutput.SelectedItem.Content=$format
    $controls.cbUalAuditDataOnly.IsChecked=($format -eq 'JSON')
    if ($format -eq 'JSON') {$controls.cmbEmailOutput.SelectedItem.Content='txt';$controls.cmbMailItemsOutput.SelectedItem.Content='No'}
    $built=Get-CommandText
    if (-not $built) { Add-Finding 'ScenarioBlocked' 'all' '' "$format : $($controls.txtErrors.Text)"; continue }
    $scenarios.Add([pscustomobject]@{Name="all-$format";Warnings=$controls.txtWarnings.Text})
    Test-MegPreview $built.Preview "all-$format"
}
foreach ($mode in 'quick','resume') {
    $controls=New-MegControls
    foreach ($key in @($exoCommands.Keys)+@($graphCommands.Keys)) { $controls[$key].IsChecked=$false }
    foreach ($key in 'txtUalIp','txtUalService','txtUalKeyword','txtUalRecordType','txtUalObjectId','txtUalSearchName') {$controls[$key].Text=''}
    $controls.cmbGlobalOutput.SelectedItem.Content='JSON'
    if ($mode -eq 'quick') { $controls.cbUALTriage.IsChecked=$true }
    else {
        $controls.dpUalStart.SelectedDate=$null;$controls.dpUalEnd.SelectedDate=$null
        $controls.txtGlobalUserId.Text='';$controls.txtUalOperations.Text=''
        $controls.txtUalSearchId.Text='11111111-1111-1111-1111-111111111111'
    }
    $built=Get-CommandText
    if (-not $built) { Add-Finding 'ScenarioBlocked' $mode '' $controls.txtErrors.Text;continue }
    $scenarios.Add([pscustomobject]@{Name=$mode;Warnings=$controls.txtWarnings.Text})
    Test-MegPreview $built.Preview $mode
}
foreach ($name in $expected) {
    if ($exported -notcontains $name -or -not $contracts.ContainsKey($name)) { Add-Finding 'MissingExport' $name '' 'Not found in explicit upstream export and source definition' }
    if (-not $observed.ContainsKey($name)) { Add-Finding 'NotExercised' $name '' 'No generated command observed' }
    foreach ($p in $script:cmdletCapabilities[$name]) {
        if ($contracts.ContainsKey($name) -and -not $contracts[$name].ContainsKey($p)) { Add-Finding 'UnknownGlobalParameter' $name $p 'GUI capability map' }
    }
}
$report=[ordered]@{
    SchemaVersion=1
    MesVersion=[string]$manifest.ModuleVersion
    CheckedUtc=[datetime]::UtcNow.ToString('o')
    SourceKind='Static source AST; no module import or tenant access'
    ExpectedCommands=$expected
    ObservedCommands=@($observed.Keys | Sort-Object)
    Scenarios=@($scenarios.ToArray())
    Findings=@($findings.ToArray())
    Contracts=$contracts
    ObservedParameters=$observed
    Limitations=@('Sampled GUI paths, not exhaustive combinations','No dynamic parameter binding, API access, permissions, runtime or completeness validation','Defaults are source expressions, not evaluated','Parameterized expressions that cannot be safely read are not type-checked')
}
if ($BaselinePath) {
    $baseline=Get-Content -LiteralPath $BaselinePath -Raw | ConvertFrom-Json
    $drift=@()
    foreach ($oldCommand in $baseline.Contracts.PSObject.Properties) {
        if (-not $contracts.ContainsKey($oldCommand.Name)) { $drift+= "Removed command: $($oldCommand.Name)";continue }
        foreach ($oldParam in $oldCommand.Value.PSObject.Properties) {
            $current=$contracts[$oldCommand.Name][$oldParam.Name]
            if (-not $current) { $drift+="Removed parameter: $($oldCommand.Name) $($oldParam.Name)";continue }
            foreach ($field in 'Type','Mandatory','ValidateSet','ValidateRange','Default') {
                if ((ConvertTo-Json -InputObject $current[$field] -Compress) -cne (ConvertTo-Json -InputObject $oldParam.Value.$field -Compress)) { $drift+="Changed $field : $($oldCommand.Name) $($oldParam.Name)" }
            }
        }
        foreach ($p in $contracts[$oldCommand.Name].Keys) { if ($oldCommand.Value.PSObject.Properties.Name -notcontains $p) { $drift+="Added parameter: $($oldCommand.Name) $p" } }
    }
    foreach ($name in $contracts.Keys) { if ($baseline.Contracts.PSObject.Properties.Name -notcontains $name) { $drift+="Added command: $name" } }
    $report['Drift']=$drift
}
$parent=Split-Path -Parent $ReportPath
if ($parent) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
$report | ConvertTo-Json -Depth 15 | Set-Content -LiteralPath $ReportPath -Encoding UTF8
Write-Host "MES $($report.MesVersion): $($observed.Count)/$($expected.Count) mapped commands exercised; $($findings.Count) findings."
$findings | Format-Table -AutoSize | Out-String | Write-Host
if ($Strict -and ($findings.Count -or $report.Drift.Count)) { throw 'MES compatibility findings require review.' }
