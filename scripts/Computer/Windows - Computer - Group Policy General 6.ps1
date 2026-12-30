<#
.SYNOPSIS
    Configures Windows policies (computer): Group Policy General 6.

.DESCRIPTION
    Writes the official policy values to the registry. This script only
    touches the policies listed below.

    How the fields work:
      - Empty field:       the setting is not touched.
      - "Enable":          sets the policy to Enabled.
      - "Disable":         sets the policy to Disabled.
      - "Not Configured":  removes the policy, the default applies.
      - Lists:             separate entries with a comma. A list replaces
                           the existing list, if the field says nothing else.
      - Characters that NinjaOne does not allow in text fields can be
        written as {amp} {pipe} {semicolon} {dollar} {lt} {gt} {excl}
        {backtick} {comma}.

    All input is checked first. If one entry is invalid, nothing is
    changed. The old values of all changes are saved as CSV file in
    C:\Windows\Logs\NinjaOne-ADMX-Policies.

.PARAMETER ConfigureInternetSettingsPreferenceExtensionPolicyProcessingAllow
    See the field description in NinjaOne.

.PARAMETER ConfigureInternetSettingsPreferenceExtensionPolicyProcessingDoNot
    See the field description in NinjaOne.

.PARAMETER ConfigureInternetSettingsPreferenceExtensionPolicyProcessingProcess
    See the field description in NinjaOne.

.PARAMETER ConfigureInternetSettingsPreferenceExtensionPolicyProcessingBackground
    See the field description in NinjaOne.

.PARAMETER ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessingAllow
    See the field description in NinjaOne.

.PARAMETER ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessingDoNot
    See the field description in NinjaOne.

.PARAMETER ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessing
    See the field description in NinjaOne.

.PARAMETER ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessing2
    See the field description in NinjaOne.

.PARAMETER ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingAllow
    See the field description in NinjaOne.

.PARAMETER ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingDoNotApply
    See the field description in NinjaOne.

.PARAMETER ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingProcessEven
    See the field description in NinjaOne.

.PARAMETER ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingBackground
    See the field description in NinjaOne.

.PARAMETER ConfigureNetworkSharesPreferenceExtensionPolicyProcessingAllow
    See the field description in NinjaOne.

.PARAMETER ConfigureNetworkSharesPreferenceExtensionPolicyProcessingDoNotApply
    See the field description in NinjaOne.

.PARAMETER ConfigureNetworkSharesPreferenceExtensionPolicyProcessingProcessEven
    See the field description in NinjaOne.

.PARAMETER ConfigureNetworkSharesPreferenceExtensionPolicyProcessingBackground
    See the field description in NinjaOne.

.PARAMETER ConfigurePowerOptionsPreferenceExtensionPolicyProcessingAllow
    See the field description in NinjaOne.

.PARAMETER ConfigurePowerOptionsPreferenceExtensionPolicyProcessingDoNotApply
    See the field description in NinjaOne.

.PARAMETER ConfigurePowerOptionsPreferenceExtensionPolicyProcessingProcessEvenIf
    See the field description in NinjaOne.

.PARAMETER ConfigurePowerOptionsPreferenceExtensionPolicyProcessingBackground
    See the field description in NinjaOne.

.NOTES
    Author:     Nico Pahatz (gipahani)
    Version:    26.12.1
    Created:    2026-12-29
    Updated:    2026-12-29
    Company:    PahatzIT e.U.

.CHANGELOG
    2026-12-29 - 26.12.1 - Initial version of the script.

.EXAMPLES
    .\Configure-Policy.ps1 -ConfigureInternetSettingsPreferenceExtensionPolicyProcessingAllow "Not Configured"
    Removes the policy of the field ConfigureInternetSettingsPreferenceExtensionPolicyProcessingAllow.
#>

[CmdletBinding()]
param (
    [string]$ConfigureInternetSettingsPreferenceExtensionPolicyProcessingAllow,
    [string]$ConfigureInternetSettingsPreferenceExtensionPolicyProcessingDoNot,
    [string]$ConfigureInternetSettingsPreferenceExtensionPolicyProcessingProcess,
    [string]$ConfigureInternetSettingsPreferenceExtensionPolicyProcessingBackground,
    [string]$ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessingAllow,
    [string]$ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessingDoNot,
    [string]$ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessing,
    [string]$ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessing2,
    [string]$ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingAllow,
    [string]$ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingDoNotApply,
    [string]$ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingProcessEven,
    [string]$ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingBackground,
    [string]$ConfigureNetworkSharesPreferenceExtensionPolicyProcessingAllow,
    [string]$ConfigureNetworkSharesPreferenceExtensionPolicyProcessingDoNotApply,
    [string]$ConfigureNetworkSharesPreferenceExtensionPolicyProcessingProcessEven,
    [string]$ConfigureNetworkSharesPreferenceExtensionPolicyProcessingBackground,
    [string]$ConfigurePowerOptionsPreferenceExtensionPolicyProcessingAllow,
    [string]$ConfigurePowerOptionsPreferenceExtensionPolicyProcessingDoNotApply,
    [string]$ConfigurePowerOptionsPreferenceExtensionPolicyProcessingProcessEvenIf,
    [string]$ConfigurePowerOptionsPreferenceExtensionPolicyProcessingBackground
)

$ErrorActionPreference = 'Stop'

$App = 'Windows'
$Topic = 'Group Policy General 6'
$LogFolder = Join-Path $env:SystemRoot 'Logs\NinjaOne-ADMX-Policies'

# Fields of this script. Format:
#   Field = Type, Parent
#     When | Registry key | Value name | Data
# Types: Switch, Choice, Number, Text, List
# When:  Enable or Disable, an option of the dropdown, or Value (field content)
# Data:  d: = DWord, q: = QWord, s: = text, x = value is removed.
#        For "Value" it is the registry type or the kind of list.
# If a field has a parent, the parent policy is enabled automatically.
$PolicyCatalogText = @'
ConfigureInternetSettingsPreferenceExtensionPolicyProcessingAllow = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{E47248BA-94CC-49c4-BBB5-9EB7F05183D0} | NoSlowLink | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{E47248BA-94CC-49c4-BBB5-9EB7F05183D0} | NoSlowLink | d:1
ConfigureInternetSettingsPreferenceExtensionPolicyProcessingDoNot = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{E47248BA-94CC-49c4-BBB5-9EB7F05183D0} | NoBackgroundPolicy | d:1
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{E47248BA-94CC-49c4-BBB5-9EB7F05183D0} | NoBackgroundPolicy | d:0
ConfigureInternetSettingsPreferenceExtensionPolicyProcessingProcess = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{E47248BA-94CC-49c4-BBB5-9EB7F05183D0} | NoGPOListChanges | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{E47248BA-94CC-49c4-BBB5-9EB7F05183D0} | NoGPOListChanges | d:1
ConfigureInternetSettingsPreferenceExtensionPolicyProcessingBackground = Choice
  Value | Software\Policies\Microsoft\Windows\Group Policy\{E47248BA-94CC-49c4-BBB5-9EB7F05183D0} | BackgroundPriorityLevel | DWord
ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessingAllow = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{17D89FEC-5C44-4972-B12D-241CAEF74509} | NoSlowLink | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{17D89FEC-5C44-4972-B12D-241CAEF74509} | NoSlowLink | d:1
ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessingDoNot = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{17D89FEC-5C44-4972-B12D-241CAEF74509} | NoBackgroundPolicy | d:1
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{17D89FEC-5C44-4972-B12D-241CAEF74509} | NoBackgroundPolicy | d:0
ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessing = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{17D89FEC-5C44-4972-B12D-241CAEF74509} | NoGPOListChanges | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{17D89FEC-5C44-4972-B12D-241CAEF74509} | NoGPOListChanges | d:1
ConfigureLocalUsersAndGroupsPreferenceExtensionPolicyProcessing2 = Choice
  Value | Software\Policies\Microsoft\Windows\Group Policy\{17D89FEC-5C44-4972-B12D-241CAEF74509} | BackgroundPriorityLevel | DWord
ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingAllow = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{3A0DBA37-F8B2-4356-83DE-3E90BD5C261F} | NoSlowLink | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{3A0DBA37-F8B2-4356-83DE-3E90BD5C261F} | NoSlowLink | d:1
ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingDoNotApply = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{3A0DBA37-F8B2-4356-83DE-3E90BD5C261F} | NoBackgroundPolicy | d:1
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{3A0DBA37-F8B2-4356-83DE-3E90BD5C261F} | NoBackgroundPolicy | d:0
ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingProcessEven = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{3A0DBA37-F8B2-4356-83DE-3E90BD5C261F} | NoGPOListChanges | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{3A0DBA37-F8B2-4356-83DE-3E90BD5C261F} | NoGPOListChanges | d:1
ConfigureNetworkOptionsPreferenceExtensionPolicyProcessingBackground = Choice
  Value | Software\Policies\Microsoft\Windows\Group Policy\{3A0DBA37-F8B2-4356-83DE-3E90BD5C261F} | BackgroundPriorityLevel | DWord
ConfigureNetworkSharesPreferenceExtensionPolicyProcessingAllow = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{6A4C88C6-C502-4f74-8F60-2CB23EDC24E2} | NoSlowLink | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{6A4C88C6-C502-4f74-8F60-2CB23EDC24E2} | NoSlowLink | d:1
ConfigureNetworkSharesPreferenceExtensionPolicyProcessingDoNotApply = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{6A4C88C6-C502-4f74-8F60-2CB23EDC24E2} | NoBackgroundPolicy | d:1
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{6A4C88C6-C502-4f74-8F60-2CB23EDC24E2} | NoBackgroundPolicy | d:0
ConfigureNetworkSharesPreferenceExtensionPolicyProcessingProcessEven = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{6A4C88C6-C502-4f74-8F60-2CB23EDC24E2} | NoGPOListChanges | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{6A4C88C6-C502-4f74-8F60-2CB23EDC24E2} | NoGPOListChanges | d:1
ConfigureNetworkSharesPreferenceExtensionPolicyProcessingBackground = Choice
  Value | Software\Policies\Microsoft\Windows\Group Policy\{6A4C88C6-C502-4f74-8F60-2CB23EDC24E2} | BackgroundPriorityLevel | DWord
ConfigurePowerOptionsPreferenceExtensionPolicyProcessingAllow = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{E62688F0-25FD-4c90-BFF5-F508B9D2E31F} | NoSlowLink | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{E62688F0-25FD-4c90-BFF5-F508B9D2E31F} | NoSlowLink | d:1
ConfigurePowerOptionsPreferenceExtensionPolicyProcessingDoNotApply = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{E62688F0-25FD-4c90-BFF5-F508B9D2E31F} | NoBackgroundPolicy | d:1
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{E62688F0-25FD-4c90-BFF5-F508B9D2E31F} | NoBackgroundPolicy | d:0
ConfigurePowerOptionsPreferenceExtensionPolicyProcessingProcessEvenIf = Switch
  Enable | Software\Policies\Microsoft\Windows\Group Policy\{E62688F0-25FD-4c90-BFF5-F508B9D2E31F} | NoGPOListChanges | d:0
  Disable | Software\Policies\Microsoft\Windows\Group Policy\{E62688F0-25FD-4c90-BFF5-F508B9D2E31F} | NoGPOListChanges | d:1
ConfigurePowerOptionsPreferenceExtensionPolicyProcessingBackground = Choice
  Value | Software\Policies\Microsoft\Windows\Group Policy\{E62688F0-25FD-4c90-BFF5-F508B9D2E31F} | BackgroundPriorityLevel | DWord
'@

#region Input functions
function Get-FieldValue {
    # NinjaOne passes script variables as environment variables.
    param ([string]$Name, [hashtable]$BoundParameters)

    $Text = if ($BoundParameters.ContainsKey($Name)) { "$($BoundParameters[$Name])" } else { [Environment]::GetEnvironmentVariable($Name) }
    $Text = "$Text".Trim()
    foreach ($Token in $Tokens.Keys) { $Text = $Text.Replace($Token, $Tokens[$Token]) }
    return $Text
}

function ConvertFrom-Catalog {
    # Reads the field definitions.
    param ([string]$Text)

    $Fields = [ordered]@{}
    $Current = $null
    foreach ($Line in ($Text -split '\r?\n' | Where-Object { $_.Trim() })) {
        if ($Line -notmatch '^\s') {
            $Name, $Rest = $Line -split ' = ', 2
            $Type, $Parent = $Rest -split ', ', 2
            $Current = [pscustomobject]@{ Name = $Name; Type = $Type; Parent = $Parent; Writes = New-Object System.Collections.Generic.List[object] }
            $Fields[$Name] = $Current
            continue
        }
        $When, $Key, $ValueName, $Data = $Line.TrimStart() -split ' \| ', 4
        $Current.Writes.Add([pscustomobject]@{ When = $When; Key = $Key; ValueName = $ValueName; Data = $Data })
    }
    return $Fields
}

function New-Change {
    # Describes one registry value that should exist (Type) or not (Remove).
    param ([string]$Field, [string]$Key, [string]$ValueName, [string]$Type, $Data)

    return [pscustomobject]@{ Field = $Field; Key = $Key; ValueName = $ValueName; Type = $Type; Data = $Data }
}

function ConvertFrom-FixedData {
    # Turns a fixed entry of the catalog into a change.
    param ([string]$Field, $Write)

    $Kind, $Content = $Write.Data -split ':', 2
    switch ($Kind) {
        'x' { return New-Change -Field $Field -Key $Write.Key -ValueName $Write.ValueName -Type 'Remove' }
        's' { return New-Change -Field $Field -Key $Write.Key -ValueName $Write.ValueName -Type 'String' -Data $Content }
        'q' { return New-Change -Field $Field -Key $Write.Key -ValueName $Write.ValueName -Type 'QWord' -Data ([long]$Content) }
        'd' { return New-Change -Field $Field -Key $Write.Key -ValueName $Write.ValueName -Type 'DWord' -Data ([uint32]$Content) }
    }
}

function Get-RemoveChange {
    # Removes everything that a field and its child fields can write.
    param ($Field)

    foreach ($Entry in @($Field) + @($Catalog.Values | Where-Object { $_.Parent -eq $Field.Name })) {
        foreach ($Write in $Entry.Writes) {
            $Type = if ($Write.When -eq 'Value' -and $Entry.Type -eq 'List') { 'ClearKey' } else { 'Remove' }
            New-Change -Field $Field.Name -Key $Write.Key -ValueName $Write.ValueName -Type $Type
        }
    }
}

function ConvertTo-ListItem {
    # Splits at commas, but not inside of JSON entries.
    param ([string]$Text)

    $Depth = 0
    $Current = ''
    foreach ($Character in $Text.ToCharArray()) {
        if ($Character -in '{', '[') { $Depth++ }
        if ($Character -in '}', ']') { $Depth-- }
        if ($Character -eq ',' -and $Depth -le 0) { $Current.Trim().Replace('{comma}', ','); $Current = '' }
        else { $Current += $Character }
    }
    $Current.Trim().Replace('{comma}', ',')
}

function ConvertTo-ContentChange {
    # Turns the text of a Number, Text, Choice or List field into changes.
    param ($Field, $Write, [string]$Text)

    $Base = @{ Field = $Field.Name; Key = $Write.Key; ValueName = $Write.ValueName }
    if ($Field.Type -eq 'List') {
        $Kind, $Prefix = $Write.Data -split ':', 2
        $Type = if ($Kind -match 'Expand') { 'ExpandString' } else { 'String' }
        if ($Kind -notmatch 'Add') { New-Change -Field $Field.Name -Key $Write.Key -ValueName '' -Type 'ClearKey' }
        $Index = 0
        foreach ($Item in @(ConvertTo-ListItem -Text $Text | Where-Object { $_ })) {
            $Index++
            $Name = "$Prefix$Index"
            if ($Kind -match 'Named') { $Name = $Item }
            if ($Kind -match 'Pairs') {
                if ($Item -notmatch '^(.+?)\s*=\s*(.*)$') { $Problems.Add("$($Field.Name): '$Item' is not valid. Use name=value."); continue }
                $Name, $Item = $Matches[1], $Matches[2]
            }
            New-Change -Field $Field.Name -Key $Write.Key -ValueName $Name -Type $Type -Data $Item
        }
        return
    }

    if ($Write.Data -in 'DWord', 'QWord') {
        $Number = [uint64]0
        $Maximum = if ($Write.Data -eq 'DWord') { [uint32]::MaxValue } else { [long]::MaxValue }
        if (-not [uint64]::TryParse($Text, [ref]$Number) -or $Number -gt $Maximum) { $Problems.Add("$($Field.Name): '$Text' is not a valid whole number."); return }
        $Data = if ($Write.Data -eq 'DWord') { [uint32]$Number } else { [long]$Number }
        return New-Change @Base -Type $Write.Data -Data $Data
    }
    if ($Field.Type -eq 'Number' -and $Text -notmatch '^\d+$') { $Problems.Add("$($Field.Name): '$Text' is not a valid whole number."); return }
    if ($Write.Data -eq 'MultiString') { return New-Change @Base -Type 'MultiString' -Data ([string[]]@(ConvertTo-ListItem -Text $Text | Where-Object { $_ })) }
    return New-Change @Base -Type $Write.Data -Data $Text.Replace('{comma}', ',')
}

function Get-FieldChange {
    # Returns all registry changes for the input of one field.
    param ($Field, [string]$Text)

    if ($Text -eq 'Not Configured') { return Get-RemoveChange -Field $Field }

    $CanDisable = $Field.Type -eq 'Switch' -or @($Field.Writes | Where-Object { $_.When -eq 'Disable' }).Count -gt 0
    if ($Text -eq 'Disable' -and $CanDisable) {
        Get-RemoveChange -Field $Field
        $Field.Writes | Where-Object { $_.When -eq 'Disable' } | ForEach-Object { ConvertFrom-FixedData -Field $Field.Name -Write $_ }
        return
    }
    if ($Field.Type -eq 'Switch' -and $Text -ne 'Enable') {
        $Problems.Add("$($Field.Name): '$Text' is not valid. Use Enable, Disable or Not Configured.")
        return
    }

    if ($Field.Parent -and -not $Inputs[$Field.Parent]) {
        $Catalog[$Field.Parent].Writes | Where-Object { $_.When -eq 'Enable' } | ForEach-Object { ConvertFrom-FixedData -Field $Field.Name -Write $_ }
    }
    $Field.Writes | Where-Object { $_.When -eq 'Enable' } | ForEach-Object { ConvertFrom-FixedData -Field $Field.Name -Write $_ }
    if ($Field.Type -eq 'Switch') { return }

    if ($Field.Type -eq 'Choice') { $Text = ($Text -split ' - ', 2)[0].Trim() }
    $Field.Writes | Where-Object { $_.When -eq 'Value' } | ForEach-Object { ConvertTo-ContentChange -Field $Field -Write $_ -Text $Text }
    if ($Field.Type -eq 'Choice') {
        $Fixed = @($Field.Writes | Where-Object { $_.When -ceq $Text })
        if ($Fixed.Count -eq 0 -and @($Field.Writes | Where-Object { $_.When -eq 'Value' }).Count -eq 0) { $Problems.Add("$($Field.Name): '$Text' is not a valid option.") }
        $Fixed | ForEach-Object { ConvertFrom-FixedData -Field $Field.Name -Write $_ }
    }
}
#endregion

#region Registry access
function Get-RegistryValueName {
    param ([string]$Key)

    $SubKey = $RegistryRoot.OpenSubKey("$KeyPrefix$Key")
    if ($null -eq $SubKey) { return }
    try { $SubKey.GetValueNames() } finally { $SubKey.Dispose() }
}

function Get-RegistryEntry {
    # Returns type and data of a value, or nothing if it does not exist.
    param ([string]$Key, [string]$ValueName)

    $SubKey = $RegistryRoot.OpenSubKey("$KeyPrefix$Key")
    if ($null -eq $SubKey) { return }
    try {
        if ($SubKey.GetValueNames() -notcontains $ValueName) { return }
        return [pscustomobject]@{
            Type = "$($SubKey.GetValueKind($ValueName))"
            Data = $SubKey.GetValue($ValueName, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
        }
    }
    finally { $SubKey.Dispose() }
}

function Set-RegistryEntry {
    param ([string]$Key, [string]$ValueName, [string]$Type, $Data)

    # The registry API expects a signed number for DWord values.
    if ($Type -eq 'DWord') { $Data = [BitConverter]::ToInt32([BitConverter]::GetBytes([uint32]$Data), 0) }
    $SubKey = $RegistryRoot.CreateSubKey("$KeyPrefix$Key")
    try { $SubKey.SetValue($ValueName, $Data, [Microsoft.Win32.RegistryValueKind]$Type) } finally { $SubKey.Dispose() }
}

function Remove-RegistryEntry {
    param ([string]$Key, [string]$ValueName)

    $SubKey = $RegistryRoot.OpenSubKey("$KeyPrefix$Key", $true)
    if ($null -eq $SubKey) { return }
    try { $SubKey.DeleteValue($ValueName, $false) } finally { $SubKey.Dispose() }
}
#endregion

#region Apply functions
function ConvertTo-CompareText {
    param ([string]$Type, $Data)

    if ($Type -eq 'DWord') { $Data = [long]$Data; if ($Data -lt 0) { $Data += 4294967296 } }
    return "$Type|$(@($Data) -join "`n")"
}

function Get-TargetState {
    # Combines all changes. Later changes win, one entry per registry value.
    $Target = [ordered]@{}
    foreach ($Change in $Changes) {
        if ($Change.Type -eq 'ClearKey') {
            foreach ($Id in @($Target.Keys | Where-Object { $Target[$_].Key -eq $Change.Key })) { $Target.Remove($Id) }
            foreach ($Name in @(Get-RegistryValueName -Key $Change.Key)) {
                $Target["$($Change.Key)|$Name".ToLowerInvariant()] = New-Change -Field $Change.Field -Key $Change.Key -ValueName $Name -Type 'Remove'
            }
            continue
        }
        $Target["$($Change.Key)|$($Change.ValueName)".ToLowerInvariant()] = $Change
    }
    return $Target
}

function Invoke-PolicyChange {
    # Applies all changes to one hive (computer or one user profile).
    param ([string]$Label)

    $Changed = 0
    foreach ($Change in (Get-TargetState).Values) {
        $Old = Get-RegistryEntry -Key $Change.Key -ValueName $Change.ValueName
        if ($Change.Type -eq 'Remove') {
            if ($null -eq $Old) { continue }
            Remove-RegistryEntry -Key $Change.Key -ValueName $Change.ValueName
            Write-Output "[Removed] ${Label}: $($Change.Field) ($($Change.ValueName))"
        }
        else {
            if ($null -ne $Old -and (ConvertTo-CompareText -Type $Old.Type -Data $Old.Data) -ceq (ConvertTo-CompareText -Type $Change.Type -Data $Change.Data)) { continue }
            Set-RegistryEntry -Key $Change.Key -ValueName $Change.ValueName -Type $Change.Type -Data $Change.Data
            Write-Output "[Set] ${Label}: $($Change.Field) ($($Change.ValueName) = $(@($Change.Data) -join ', '))"
        }
        $Changed++
        $Backup.Add([pscustomobject]@{
                Target = $Label; Key = $Change.Key; ValueName = $Change.ValueName
                OldType = if ($Old) { $Old.Type } else { 'None' }; OldData = if ($Old) { @($Old.Data) -join '; ' } else { '' }
            })
    }
    Write-Output "[Info] ${Label}: $Changed values changed."
}

function Save-Backup {
    # Saves the old values and keeps the 30 newest files of this script.
    if ($Backup.Count -eq 0) { return }
    if (-not (Test-Path -Path $LogFolder)) { $null = New-Item -Path $LogFolder -ItemType Directory -Force }
    $BaseName = "Policy_$("$App-$Topic" -replace '[^A-Za-z0-9]+', '-')"
    $File = Join-Path $LogFolder "$($BaseName)_$(Get-Date -Format 'yyyyMMdd_HHmmss_fff').csv"
    $Backup | Export-Csv -Path $File -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    Write-Output "[Info] Old values saved: $File"
    Get-ChildItem -Path $LogFolder -Filter "$($BaseName)_*.csv" | Sort-Object -Property Name -Descending |
        Select-Object -Skip 30 | Remove-Item -Force -ErrorAction SilentlyContinue
}
#endregion

#region Read and check the input
$Tokens = @{
    '{amp}' = '&'; '{pipe}' = '|'; '{semicolon}' = ';'; '{dollar}' = '$'
    '{lt}' = '<'; '{gt}' = '>'; '{excl}' = '!'; '{backtick}' = "$([char]96)"
}
$Problems = New-Object System.Collections.Generic.List[string]
$Backup = New-Object System.Collections.Generic.List[object]
$Catalog = ConvertFrom-Catalog -Text $PolicyCatalogText
$Inputs = @{}
foreach ($Name in $Catalog.Keys) { $Inputs[$Name] = Get-FieldValue -Name $Name -BoundParameters $PSBoundParameters }

$Changes = @(foreach ($Field in $Catalog.Values) { if ($Inputs[$Field.Name]) { Get-FieldChange -Field $Field -Text $Inputs[$Field.Name] } })

if ($Problems.Count -gt 0) {
    Write-Output '[Error] Nothing was changed. Please correct the following entries:'
    $Problems | ForEach-Object { Write-Output "  - $_" }
    exit 1
}
if ($Changes.Count -eq 0) {
    Write-Output '[Error] No setting was selected. Nothing was changed.'
    exit 1
}
#endregion

#region Apply
try {
    $Identity = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
    if (-not $Identity.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw 'Administrator rights are required. Run the script as System. Nothing was changed.'
    }

    Write-Output "[Info] $App policies (computer): $Topic"
    $RegistryRoot = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', 'Registry64')
    $KeyPrefix = ''
    try { Invoke-PolicyChange -Label 'Computer' } finally { Save-Backup }
    Write-Output '[Info] Done. Some settings need a restart of the app or the computer.'
    exit 0
}
catch {
    Write-Output "[Error] $($_.Exception.Message)"
    exit 1
}
#endregion
