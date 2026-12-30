<#
.SYNOPSIS
    Configures Chromium browser policies: Performance and Memory.

.DESCRIPTION
    Sets Chromium browser policies in the registry. This script only
    touches the policies listed below.
    The values apply to Edge, Chrome, Chromium, Brave, Vivaldi, Helium and
    Yandex, also if a browser is installed later. Policies that Edge does
    not know or handles differently are not written for Edge.

    How the fields work:
      - Empty field:       the setting is not touched.
      - "Not Configured":  the policy is removed, the browser default applies.
      - Lists:             separate entries with a comma. A list always
                           replaces the existing list.
      - Characters that NinjaOne does not allow in text fields can be
        written as {amp} {pipe} {semicolon} {dollar} {lt} {gt} {excl}.

    All input is checked first. If one entry is invalid, nothing is
    changed. Before a change the existing policies are exported to
    C:\Windows\Logs\NinjaOne-ADMX-Policies.

.PARAMETER PolicyMode
    Mandatory:   users cannot change the setting (default).
    Recommended: users can change the setting. Policies that are only
                 offered in one mode always use that mode.

.PARAMETER AllowBackForwardCacheForCacheControlNoStorePageEnabled
    See the field description in NinjaOne.

.PARAMETER BackgroundTabFreezingEnabled
    See the field description in NinjaOne.

.PARAMETER BatterySaverModeAvailability
    See the field description in NinjaOne.

.PARAMETER CpuPerformanceTierOverride
    See the field description in NinjaOne.

.PARAMETER EnableUnsafeSwiftShader
    See the field description in NinjaOne.

.PARAMETER FetchKeepaliveDurationSecondsOnShutdown
    See the field description in NinjaOne.

.PARAMETER ForceForegroundPriorityForAllTabs
    See the field description in NinjaOne.

.PARAMETER ForceForegroundPriorityForUrls
    See the field description in NinjaOne.

.PARAMETER HardwareAccelerationModeEnabled
    See the field description in NinjaOne.

.PARAMETER HighEfficiencyModeEnabled
    See the field description in NinjaOne.

.PARAMETER IntensiveWakeUpThrottlingEnabled
    See the field description in NinjaOne.

.PARAMETER MemorySaverModeSavings
    See the field description in NinjaOne.

.PARAMETER RestrictCoreSharingOnRenderer
    See the field description in NinjaOne.

.PARAMETER StaticStorageQuotaEnabled
    See the field description in NinjaOne.

.PARAMETER TabDiscardingExceptions
    See the field description in NinjaOne.

.PARAMETER TotalMemoryLimitMb
    See the field description in NinjaOne.

.PARAMETER WindowOcclusionEnabled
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
    .\Configure-Browser.ps1 -AllowBackForwardCacheForCacheControlNoStorePageEnabled "Not Configured"
    Removes the policy AllowBackForwardCacheForCacheControlNoStorePageEnabled.
#>

[CmdletBinding()]
param (
    [string]$PolicyMode,
    [string]$AllowBackForwardCacheForCacheControlNoStorePageEnabled,
    [string]$BackgroundTabFreezingEnabled,
    [string]$BatterySaverModeAvailability,
    [string]$CpuPerformanceTierOverride,
    [string]$EnableUnsafeSwiftShader,
    [string]$FetchKeepaliveDurationSecondsOnShutdown,
    [string]$ForceForegroundPriorityForAllTabs,
    [string]$ForceForegroundPriorityForUrls,
    [string]$HardwareAccelerationModeEnabled,
    [string]$HighEfficiencyModeEnabled,
    [string]$IntensiveWakeUpThrottlingEnabled,
    [string]$MemorySaverModeSavings,
    [string]$RestrictCoreSharingOnRenderer,
    [string]$StaticStorageQuotaEnabled,
    [string]$TabDiscardingExceptions,
    [string]$TotalMemoryLimitMb,
    [string]$WindowOcclusionEnabled
)

$ErrorActionPreference = 'Stop'

$Topic = 'Performance and Memory'
$LogFolder = Join-Path $env:SystemRoot 'Logs\NinjaOne-ADMX-Policies'
$NotConfigured = 'Not Configured'

# Registry keys of the browsers below HKLM:\SOFTWARE\Policies
$PolicyKeys = @(
    'Microsoft\Edge'
    'Google\Chrome'
    'Chromium'
    'BraveSoftware\Brave'
    'Vivaldi'
    'Helium'
    'imput\Helium'
    'YandexBrowser'
)

# Policies of this script. Format: Type[Flags]: Name Name Name
# Types: B = Boolean, I = Integer, S = Text, J = JSON text, L = List
# Flags: r = can be mandatory or recommended, o = only recommended,
#        m = needs a managed device, e = fixed values from a dropdown
#        x = not written for Edge, y = for Edge only as mandatory value
#        d = folder, a subfolder per browser is added
$PolicyCatalogText = @'
B:
  AllowBackForwardCacheForCacheControlNoStorePageEnabled
  EnableUnsafeSwiftShader
  ForceForegroundPriorityForAllTabs
  HardwareAccelerationModeEnabled
  IntensiveWakeUpThrottlingEnabled
  RestrictCoreSharingOnRenderer
  StaticStorageQuotaEnabled
  WindowOcclusionEnabled
Bx:
  BackgroundTabFreezingEnabled
  HighEfficiencyModeEnabled
Ire:
  BatterySaverModeAvailability
I:
  CpuPerformanceTierOverride
  FetchKeepaliveDurationSecondsOnShutdown
  TotalMemoryLimitMb
L:
  ForceForegroundPriorityForUrls
Ixe:
  MemorySaverModeSavings
Lx:
  TabDiscardingExceptions
'@

#region Functions
function Split-ListText {
    # Splits at commas, but not inside of JSON entries.
    param ([string]$Text)

    $Depth = 0
    $Current = ''
    foreach ($Character in $Text.ToCharArray()) {
        if ($Character -in '{', '[') { $Depth++ }
        if ($Character -in '}', ']') { $Depth-- }
        if ($Character -eq ',' -and $Depth -le 0) { $Current.Trim(); $Current = '' }
        else { $Current += $Character }
    }
    $Current.Trim()
}

function ConvertTo-PolicyValue {
    # Converts the text of a field into the type of the policy.
    param ($Policy, [string]$Text)

    if ($Policy.IsDropdown) { $Text = ($Text -split ' - ', 2)[0].Trim() }

    switch ($Policy.Type) {
        'B' {
            if ($Text -in 'Enable', 'true', '1') { return $true }
            if ($Text -in 'Disable', 'false', '0') { return $false }
            $Problems.Add("$($Policy.Name): '$Text' is not valid. Use Enable or Disable.")
        }
        'I' {
            $Number = 0
            if ([int]::TryParse($Text, [ref]$Number) -and $Number -ge 0) { return $Number }
            $Problems.Add("$($Policy.Name): '$Text' is not a whole number.")
        }
        'J' {
            try { $null = $Text | ConvertFrom-Json; if ($Text -match '^\s*[\[{]') { return $Text } } catch { $null = $_ }
            $Problems.Add("$($Policy.Name): the value is not valid JSON.")
        }
        'L' {
            $Items = @(Split-ListText -Text $Text | Where-Object { $_ })
            return , $Items
        }
        'S' { return $Text }
    }
}

function Test-PolicyExists {
    param ([string]$Path, [string]$Name)

    if (Test-Path -Path "$Path\$Name") { return $true }
    return (Test-Path -Path $Path) -and ($null -ne (Get-Item -Path $Path).GetValue($Name))
}

function Test-PolicyValue {
    # Checks whether a policy already has the wanted value.
    param ([string]$Path, $Policy)

    if ($Policy.Type -eq 'L') {
        if (-not (Test-Path -Path "$Path\$($Policy.Name)")) { return $false }
        $Key = Get-Item -Path "$Path\$($Policy.Name)"
        $Current = @($Key.GetValueNames() | Sort-Object -Property { [int]($_ -replace '\D', '') } | ForEach-Object { $Key.GetValue($_) })
        return ($Current -join "`n") -ceq (@($Policy.Value) -join "`n")
    }
    if (-not (Test-PolicyExists -Path $Path -Name $Policy.Name)) { return $false }
    $Current = (Get-Item -Path $Path).GetValue($Policy.Name)
    if ($Policy.Type -in 'B', 'I') { return "$Current" -eq "$([int]$Policy.Value)" }
    return "$Current" -ceq "$($Policy.Value)"
}

function Remove-PolicyValue {
    # Removes a policy, stored as value or as list, from one location.
    param ([string]$Path, [string]$Name)

    if (Test-Path -Path $Path) {
        Remove-ItemProperty -Path $Path -Name $Name -Force -ErrorAction SilentlyContinue
    }
    if (Test-Path -Path "$Path\$Name") { Remove-Item -Path "$Path\$Name" -Recurse -Force }
}

function Set-PolicyValue {
    param ([string]$Path, $Policy)

    if ($Policy.Type -eq 'L') {
        $ListPath = "$Path\$($Policy.Name)"
        $null = New-Item -Path $ListPath -Force
        $Index = 0
        foreach ($Item in $Policy.Value) {
            $Index++
            $null = New-ItemProperty -Path $ListPath -Name "$Index" -Value ([string]$Item) -PropertyType String -Force
        }
        return
    }
    if (-not (Test-Path -Path $Path)) { $null = New-Item -Path $Path -Force }
    if ($Policy.Type -in 'B', 'I') {
        $null = New-ItemProperty -Path $Path -Name $Policy.Name -Value ([int]$Policy.Value) -PropertyType DWord -Force
    }
    else {
        $null = New-ItemProperty -Path $Path -Name $Policy.Name -Value ([string]$Policy.Value) -PropertyType String -Force
    }
}

function Backup-BrowserPolicy {
    # Exports the policies of one browser and keeps the 30 newest backups.
    param ([string]$PolicyKey)

    if (-not (Test-Path -Path "HKLM:\SOFTWARE\Policies\$PolicyKey")) { return }
    if (-not (Test-Path -Path $LogFolder)) { $null = New-Item -Path $LogFolder -ItemType Directory -Force }

    $FileName = "BrowserPolicies_$($PolicyKey -replace '\\', '-')"
    $BackupFile = Join-Path $LogFolder "$($FileName)_$(Get-Date -Format 'yyyyMMdd_HHmmss_fff').reg"
    $Export = Start-Process -FilePath "$env:SystemRoot\System32\reg.exe" -Wait -PassThru -WindowStyle Hidden `
        -ArgumentList 'export', "`"HKLM\SOFTWARE\Policies\$PolicyKey`"", "`"$BackupFile`"", '/y'
    if ($Export.ExitCode -ne 0 -or -not (Test-Path -Path $BackupFile)) {
        throw "The backup of the existing policies ($PolicyKey) failed. The script stops here."
    }
    Write-Output "[Info] Backup of the existing policies: $BackupFile"
    Get-ChildItem -Path $LogFolder -Filter "$($FileName)_*.reg" | Sort-Object -Property Name -Descending |
        Select-Object -Skip 30 | Remove-Item -Force -ErrorAction SilentlyContinue
}
#endregion

#region Read and check the input
function Get-FieldValue {
    # NinjaOne passes script variables as environment variables.
    param ([string]$Name, [hashtable]$BoundParameters)

    $Text = if ($BoundParameters.ContainsKey($Name)) { "$($BoundParameters[$Name])" } else { [Environment]::GetEnvironmentVariable($Name) }
    $Text = "$Text".Trim()
    foreach ($Token in $Tokens.Keys) { $Text = $Text.Replace($Token, $Tokens[$Token]) }
    return $Text
}

$Tokens = @{
    '{amp}' = '&'; '{pipe}' = '|'; '{semicolon}' = ';'; '{dollar}' = '$'
    '{lt}' = '<'; '{gt}' = '>'; '{excl}' = '!'
}
$Problems = New-Object System.Collections.Generic.List[string]
$Plan = New-Object System.Collections.Generic.List[object]

$Mode = Get-FieldValue -Name 'PolicyMode' -BoundParameters $PSBoundParameters
if ($Mode -notin '', 'Mandatory', 'Recommended') {
    $Problems.Add("PolicyMode: '$Mode' is not valid. Allowed: Mandatory, Recommended.")
}

$Definition = ''
foreach ($Entry in ($PolicyCatalogText -split '\s+' | Where-Object { $_ })) {
    if ($Entry.EndsWith(':')) { $Definition = $Entry.TrimEnd(':'); continue }

    $Text = Get-FieldValue -Name $Entry -BoundParameters $PSBoundParameters
    if (-not $Text) { continue }

    $Policy = [pscustomobject]@{
        Name       = $Entry
        Type       = $Definition.Substring(0, 1)
        IsDropdown = $Definition -cmatch 'e'
        NotForEdge = $Definition -cmatch 'x'
        EdgeFixed  = $Definition -cmatch 'y'
        IsFolder   = $Definition -cmatch 'd'
        Folder     = $null
        Mode       = 'Mandatory'
        Remove     = $Text -eq $NotConfigured
        Value      = $null
    }
    if ($Definition -cmatch 'o' -or ($Mode -eq 'Recommended' -and $Definition -cmatch 'r')) { $Policy.Mode = 'Recommended' }
    if (-not $Policy.Remove) { $Policy.Value = ConvertTo-PolicyValue -Policy $Policy -Text $Text }
    if ($Policy.IsFolder -and -not $Policy.Remove) { $Policy.Folder = $Text.TrimEnd('\') }
    $Plan.Add($Policy)
}

if ($Problems.Count -gt 0) {
    Write-Output '[Error] Nothing was changed. Please correct the following entries:'
    $Problems | ForEach-Object { Write-Output "  - $_" }
    exit 1
}
if ($Plan.Count -eq 0) {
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

    Write-Output "[Info] Chromium browser policies: $Topic"

    foreach ($PolicyKey in $PolicyKeys) {
        $RootPath = "HKLM:\SOFTWARE\Policies\$PolicyKey"
        $BackupDone = $false
        Write-Output "[Info] Registry key: $RootPath"

        foreach ($Policy in $Plan) {
            $Name = $Policy.Name
            if ($PolicyKey -eq 'Microsoft\Edge' -and ($Policy.NotForEdge -or ($Policy.EdgeFixed -and $Policy.Mode -eq 'Recommended'))) {
                Write-Output "[Skipped] $Name (not for Edge)"
                continue
            }
            if ($Policy.Folder) { $Policy.Value = "$($Policy.Folder)\$($PolicyKey.Split('\')[-1])" }
            $TargetPath, $OtherPath = if ($Policy.Mode -eq 'Recommended') { "$RootPath\Recommended", $RootPath } else { $RootPath, "$RootPath\Recommended" }
            $InOther = Test-PolicyExists -Path $OtherPath -Name $Name

            # Unchanged values stay untouched, so nothing is reinstalled.
            $IsUnchanged = if ($Policy.Remove) { -not $InOther -and -not (Test-PolicyExists -Path $TargetPath -Name $Name) }
            else { -not $InOther -and (Test-PolicyValue -Path $TargetPath -Policy $Policy) }
            if ($IsUnchanged) {
                Write-Output "[Unchanged] $($Policy.Name)"
                continue
            }

            if (-not $BackupDone) { Backup-BrowserPolicy -PolicyKey $PolicyKey; $BackupDone = $true }

            if ($InOther) { Remove-PolicyValue -Path $OtherPath -Name $Name }
            if ($Policy.Remove) {
                Remove-PolicyValue -Path $TargetPath -Name $Name
                Write-Output "[Removed] $($Policy.Name)"
                continue
            }
            if (-not (Test-PolicyValue -Path $TargetPath -Policy $Policy)) {
                Remove-PolicyValue -Path $TargetPath -Name $Name
                Set-PolicyValue -Path $TargetPath -Policy $Policy
            }
            Write-Output "[Set] $($Policy.Name) = $(@($Policy.Value) -join ', ') ($($Policy.Mode))"
        }
    }

    Write-Output '[Info] Done. Some settings need a restart of the browser. Check the result with the policy page, for example edge://policy or chrome://policy.'
    exit 0
}
catch {
    Write-Output "[Error] $($_.Exception.Message)"
    exit 1
}
#endregion
