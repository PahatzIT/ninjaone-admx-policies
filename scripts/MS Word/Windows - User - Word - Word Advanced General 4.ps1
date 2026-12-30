<#
.SYNOPSIS
    Configures Word policies (user): Word Advanced General 4.

.DESCRIPTION
    Writes the official policy values to the registry. This script only
    touches the policies listed below.
    These policies only exist per user. The script runs as System and sets
    them for all existing user profiles and for the default profile, so new
    users get them too. It can run again at every sign-in, values that
    already match stay untouched.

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

.PARAMETER MarkFormattingInconsistenciesCheckToEnforceSettingOnUncheckToEnforce
    See the field description in NinjaOne.

.PARAMETER MarkFormattingInconsistenciesColorForMarkingFormattingInconsistencies
    See the field description in NinjaOne.

.PARAMETER AutoKeyboardSwitching
    See the field description in NinjaOne.

.PARAMETER CustomMarkupWarning
    See the field description in NinjaOne.

.PARAMETER AllowFormattingAndLabelsToTrackDataPoints
    See the field description in NinjaOne.

.PARAMETER SetTheMinimumZoomLevelForExpandCollapseOnObjectUI
    See the field description in NinjaOne.

.PARAMETER SetTheMaximumZoomLevelForExpandCollapseOnObjectUI
    See the field description in NinjaOne.

.PARAMETER SkipOpeningLocalFilesWithLongPaths
    See the field description in NinjaOne.

.PARAMETER DisableFeaturesNotSupportedBySpecifiedBrowsers
    See the field description in NinjaOne.

.PARAMETER CheckIfWordIsTheDefaultEditorForAllOtherWebPages
    See the field description in NinjaOne.

.PARAMETER RelyOnCSSForFontFormatting
    See the field description in NinjaOne.

.PARAMETER DoNotCompressTheInlinedImagesInsertedInOutlook
    See the field description in NinjaOne.

.PARAMETER SpecifyDefaultQualityOfCompressionDoneOnInlinedImagesInsertedIn
    See the field description in NinjaOne.

.PARAMETER AllowAdvancedTypographyFeaturesForOutlook
    See the field description in NinjaOne.

.PARAMETER DefaultFileLocation
    See the field description in NinjaOne.

.PARAMETER ClipartPictures
    See the field description in NinjaOne.

.PARAMETER AutoRecoverFiles
    See the field description in NinjaOne.

.PARAMETER Tools
    See the field description in NinjaOne.

.PARAMETER Startup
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
    .\Configure-Policy.ps1 -MarkFormattingInconsistenciesCheckToEnforceSettingOnUncheckToEnforce "Not Configured"
    Removes the policy of the field MarkFormattingInconsistenciesCheckToEnforceSettingOnUncheckToEnforce.
#>

[CmdletBinding()]
param (
    [string]$MarkFormattingInconsistenciesCheckToEnforceSettingOnUncheckToEnforce,
    [string]$MarkFormattingInconsistenciesColorForMarkingFormattingInconsistencies,
    [string]$AutoKeyboardSwitching,
    [string]$CustomMarkupWarning,
    [string]$AllowFormattingAndLabelsToTrackDataPoints,
    [string]$SetTheMinimumZoomLevelForExpandCollapseOnObjectUI,
    [string]$SetTheMaximumZoomLevelForExpandCollapseOnObjectUI,
    [string]$SkipOpeningLocalFilesWithLongPaths,
    [string]$DisableFeaturesNotSupportedBySpecifiedBrowsers,
    [string]$CheckIfWordIsTheDefaultEditorForAllOtherWebPages,
    [string]$RelyOnCSSForFontFormatting,
    [string]$DoNotCompressTheInlinedImagesInsertedInOutlook,
    [string]$SpecifyDefaultQualityOfCompressionDoneOnInlinedImagesInsertedIn,
    [string]$AllowAdvancedTypographyFeaturesForOutlook,
    [string]$DefaultFileLocation,
    [string]$ClipartPictures,
    [string]$AutoRecoverFiles,
    [string]$Tools,
    [string]$Startup
)

$ErrorActionPreference = 'Stop'

$App = 'Word'
$Topic = 'Word Advanced General 4'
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
MarkFormattingInconsistenciesCheckToEnforceSettingOnUncheckToEnforce = Switch
  Enable | software\policies\microsoft\office\16.0\word\options | markformatting | d:1
  Disable | software\policies\microsoft\office\16.0\word\options | markformatting | d:0
MarkFormattingInconsistenciesColorForMarkingFormattingInconsistencies = Choice
  1 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:0
  2 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:255
  3 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:128
  4 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:3368703
  5 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:52479
  6 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:10079487
  7 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:6710937
  8 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:65280
  9 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:32768
  10 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:13056
  11 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:13434828
  12 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:3355392
  13 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:3381606
  14 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16711680
  15 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:8388608
  16 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16776960
  17 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:8421376
  18 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16777113
  19 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16777215
  20 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:10040064
  21 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16737792
  22 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16750848
  23 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:65535
  24 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:32896
  25 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:13434879
  26 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16711935
  27 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:8388736
  28 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:13158
  29 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:3355545
  30 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:10079232
  31 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:3394764
  32 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16763904
  33 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:10040166
  34 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16751052
  35 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:16764057
  36 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:13408767
  37 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:8421504
  38 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:12632256
  39 | software\policies\microsoft\shared tools\proofing tools | formatconsistencywavyunderlinecolor | d:8421504
AutoKeyboardSwitching = Switch
  Enable | software\policies\microsoft\office\16.0\word\options | autokey | d:1
  Disable | software\policies\microsoft\office\16.0\word\options | autokey | d:0
CustomMarkupWarning = Choice
  Value | software\policies\microsoft\office\16.0\word\options | custommarkupwarning | DWord
AllowFormattingAndLabelsToTrackDataPoints = Switch
  Enable | software\policies\microsoft\office\16.0\word\options | charttrackingrefbased | d:1
  Disable | software\policies\microsoft\office\16.0\word\options | charttrackingrefbased | d:0
SetTheMinimumZoomLevelForExpandCollapseOnObjectUI = Number
  Value | software\policies\microsoft\office\16.0\word\options | mineczoom | DWord
SetTheMaximumZoomLevelForExpandCollapseOnObjectUI = Number
  Value | software\policies\microsoft\office\16.0\word\options | maxeczoom | DWord
SkipOpeningLocalFilesWithLongPaths = Switch
  Enable | software\policies\microsoft\office\16.0\word | skipopenduetolonglocalpath | d:1
  Disable | software\policies\microsoft\office\16.0\word | skipopenduetolonglocalpath | d:0
DisableFeaturesNotSupportedBySpecifiedBrowsers = Switch
  Enable | software\policies\microsoft\office\16.0\word\internet | donotoptimizeforbrowser | d:0
  Disable | software\policies\microsoft\office\16.0\word\internet | donotoptimizeforbrowser | d:1
CheckIfWordIsTheDefaultEditorForAllOtherWebPages = Switch
  Enable | software\policies\microsoft\office\16.0\common\internet | donotcheckifwordisdefaulthtmleditor | d:0
  Disable | software\policies\microsoft\office\16.0\common\internet | donotcheckifwordisdefaulthtmleditor | d:1
RelyOnCSSForFontFormatting = Switch
  Enable | software\policies\microsoft\office\16.0\common\mailsettings | usecssinhtml | d:1
  Disable | software\policies\microsoft\office\16.0\common\mailsettings | usecssinhtml | d:0
DoNotCompressTheInlinedImagesInsertedInOutlook = Switch
  Enable | software\policies\microsoft\office\16.0\common\mailsettings | outlookdonotcompressimages | d:1
  Disable | software\policies\microsoft\office\16.0\common\mailsettings | outlookdonotcompressimages | d:0
SpecifyDefaultQualityOfCompressionDoneOnInlinedImagesInsertedIn = Choice
  Value | software\policies\microsoft\office\16.0\common\mailsettings | oulookimagedpiindex | DWord
AllowAdvancedTypographyFeaturesForOutlook = Switch
  Enable | software\policies\microsoft\office\16.0\common\mailsettings | advancedtypographyall | d:1
  Disable | software\policies\microsoft\office\16.0\common\mailsettings | advancedtypographyall | d:0
DefaultFileLocation = Text
  Value | software\policies\microsoft\office\16.0\word\options | doc-path | ExpandString
ClipartPictures = Text
  Value | software\policies\microsoft\office\16.0\word\options | picture-path | ExpandString
AutoRecoverFiles = Text
  Value | software\policies\microsoft\office\16.0\word\options | autosave-path | ExpandString
Tools = Text
  Value | software\policies\microsoft\office\16.0\word\options | tools-path | ExpandString
Startup = Text
  Value | software\policies\microsoft\office\16.0\word\options | startup-path | ExpandString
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
    $BaseName = "Policy_$("$App-$Topic" -replace '[^A-Za-z0-9]+', '-')-User"
    $File = Join-Path $LogFolder "$($BaseName)_$(Get-Date -Format 'yyyyMMdd_HHmmss_fff').csv"
    $Backup | Export-Csv -Path $File -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    Write-Output "[Info] Old values saved: $File"
    Get-ChildItem -Path $LogFolder -Filter "$($BaseName)_*.csv" | Sort-Object -Property Name -Descending |
        Select-Object -Skip 30 | Remove-Item -Force -ErrorAction SilentlyContinue
}

function Get-UserHive {
    # Lists all real user profiles and the default profile for new users.
    $ProfileList = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
    foreach ($Entry in Get-ChildItem -Path $ProfileList | Where-Object { $_.PSChildName -match '^S-1-(5-21|12-1)-[\d-]+$' }) {
        $Path = [Environment]::ExpandEnvironmentVariables("$($Entry.GetValue('ProfileImagePath'))")
        if ($Path) { [pscustomobject]@{ Label = Split-Path -Path $Path -Leaf; Sid = $Entry.PSChildName; File = Join-Path $Path 'NTUSER.DAT' } }
    }
    $DefaultPath = [Environment]::ExpandEnvironmentVariables("$((Get-Item -Path $ProfileList).GetValue('Default'))")
    [pscustomobject]@{ Label = 'New users'; Sid = ''; File = Join-Path $DefaultPath 'NTUSER.DAT' }
}

function Invoke-RegCommand {
    # Loads or unloads a hive with reg.exe and returns the exit code.
    param ([string[]]$Arguments)

    return (Start-Process -FilePath "$env:SystemRoot\System32\reg.exe" -ArgumentList $Arguments -Wait -PassThru -WindowStyle Hidden).ExitCode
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
$Mutex = $null
try {
    $Identity = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
    if (-not $Identity.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw 'Administrator rights are required. Run the script as System. Nothing was changed.'
    }

    Write-Output "[Info] $App policies (user): $Topic"
    # Only one user policy script may load profiles at the same time.
    $Mutex = New-Object System.Threading.Mutex($false, 'Global\NinjaOne-ADMX-Policies-UserPolicy')
    try { $HasMutex = $Mutex.WaitOne([TimeSpan]::FromMinutes(15)) } catch [System.Threading.AbandonedMutexException] { $HasMutex = $true }
    if (-not $HasMutex) { throw 'Another user policy script is still running. Nothing was changed.' }

    $RegistryRoot = [Microsoft.Win32.RegistryKey]::OpenBaseKey('Users', 'Registry64')
    $LoadedSids = @($RegistryRoot.GetSubKeyNames())
    $Failed = 0
    foreach ($UserHive in Get-UserHive) {
        $MountName = $UserHive.Sid
        $IsMounted = $false
        try {
            if (-not $UserHive.Sid -or $LoadedSids -notcontains $UserHive.Sid) {
                if (-not (Test-Path -LiteralPath $UserHive.File)) { Write-Output "[Info] $($UserHive.Label): no profile data, skipped."; continue }
                $MountName = "AdmxPolicies_$PID"
                if ((Invoke-RegCommand -Arguments 'load', "HKU\$MountName", "`"$($UserHive.File)`"") -ne 0) { throw 'the profile could not be loaded, it may be in use.' }
                $IsMounted = $true
            }
            $KeyPrefix = "$MountName\"
            Invoke-PolicyChange -Label $UserHive.Label
        }
        catch {
            $Failed++
            Write-Output "[Warning] $($UserHive.Label): $($_.Exception.Message)"
        }
        finally {
            if ($IsMounted) {
                for ($Try = 1; $Try -le 5; $Try++) {
                    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
                    if ((Invoke-RegCommand -Arguments 'unload', "HKU\$MountName") -eq 0) { $IsMounted = $false; break }
                    Start-Sleep -Seconds 1
                }
                if ($IsMounted) { $Failed++; Write-Output "[Warning] $($UserHive.Label): the profile could not be unloaded. It is free again after a restart." }
            }
        }
        if ($IsMounted) { break }
    }
    Save-Backup
    if ($Failed -gt 0) { throw "$Failed profiles could not be processed. See the warnings above." }
    Write-Output '[Info] Done. Users may have to sign out and in again.'
    exit 0
}
catch {
    Write-Output "[Error] $($_.Exception.Message)"
    exit 1
}
finally {
    if ($Mutex) { if ($HasMutex) { $Mutex.ReleaseMutex() }; $Mutex.Dispose() }
}
#endregion
