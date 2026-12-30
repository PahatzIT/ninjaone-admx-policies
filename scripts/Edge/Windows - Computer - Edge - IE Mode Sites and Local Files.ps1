<#
.SYNOPSIS
    Configures Microsoft Edge policies: IE Mode Sites and Local Files.

.DESCRIPTION
    Sets Microsoft Edge policies in the registry. This script only
    touches the policies listed below.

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

.PARAMETER DelayNavigationsForInitialSiteListDownload
    See the field description in NinjaOne.

.PARAMETER EnterpriseModeSiteListManagerAllowed
    See the field description in NinjaOne.

.PARAMETER HideInternetExplorerRedirectUXForIncompatibleSitesEnabled
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationCloudNeutralSitesReporting
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationCloudSiteList
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationCloudUserSitesReporting
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationLocalFileAllowed
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationLocalFileExtensionAllowList
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationLocalFileShowContextMenu
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationLocalMhtFileAllowed
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationLocalSiteListExpirationDays
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationSiteList
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationSiteListRefreshInterval
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationSiteRedirect
    See the field description in NinjaOne.

.PARAMETER InternetExplorerIntegrationZoneIdentifierMhtFileAllowed
    See the field description in NinjaOne.

.PARAMETER NavigationDelayForInitialSiteListDownloadTimeout
    See the field description in NinjaOne.

.PARAMETER RedirectSitesFromInternetExplorerPreventBHOInstall
    See the field description in NinjaOne.

.PARAMETER RedirectSitesFromInternetExplorerRedirectMode
    See the field description in NinjaOne.

.PARAMETER SendIntranetToInternetExplorer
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
    .\Configure-Browser.ps1 -DelayNavigationsForInitialSiteListDownload "Not Configured"
    Removes the policy DelayNavigationsForInitialSiteListDownload.
#>

[CmdletBinding()]
param (
    [string]$PolicyMode,
    [string]$DelayNavigationsForInitialSiteListDownload,
    [string]$EnterpriseModeSiteListManagerAllowed,
    [string]$HideInternetExplorerRedirectUXForIncompatibleSitesEnabled,
    [string]$InternetExplorerIntegrationCloudNeutralSitesReporting,
    [string]$InternetExplorerIntegrationCloudSiteList,
    [string]$InternetExplorerIntegrationCloudUserSitesReporting,
    [string]$InternetExplorerIntegrationLocalFileAllowed,
    [string]$InternetExplorerIntegrationLocalFileExtensionAllowList,
    [string]$InternetExplorerIntegrationLocalFileShowContextMenu,
    [string]$InternetExplorerIntegrationLocalMhtFileAllowed,
    [string]$InternetExplorerIntegrationLocalSiteListExpirationDays,
    [string]$InternetExplorerIntegrationSiteList,
    [string]$InternetExplorerIntegrationSiteListRefreshInterval,
    [string]$InternetExplorerIntegrationSiteRedirect,
    [string]$InternetExplorerIntegrationZoneIdentifierMhtFileAllowed,
    [string]$NavigationDelayForInitialSiteListDownloadTimeout,
    [string]$RedirectSitesFromInternetExplorerPreventBHOInstall,
    [string]$RedirectSitesFromInternetExplorerRedirectMode,
    [string]$SendIntranetToInternetExplorer
)

$ErrorActionPreference = 'Stop'

$Topic = 'IE Mode Sites and Local Files'
$LogFolder = Join-Path $env:SystemRoot 'Logs\NinjaOne-ADMX-Policies'
$NotConfigured = 'Not Configured'

# Registry keys of the browsers below HKLM:\SOFTWARE\Policies
$PolicyKeys = @(
    'Microsoft\Edge'
)

# Policies of this script. Format: Type[Flags]: Name Name Name
# Types: B = Boolean, I = Integer, S = Text, J = JSON text, L = List
# Flags: r = can be mandatory or recommended, o = only recommended,
#        m = needs a managed device, e = fixed values from a dropdown
$PolicyCatalogText = @'
Ie:
  DelayNavigationsForInitialSiteListDownload
  InternetExplorerIntegrationSiteRedirect
B:
  EnterpriseModeSiteListManagerAllowed
  HideInternetExplorerRedirectUXForIncompatibleSitesEnabled
  InternetExplorerIntegrationLocalFileAllowed
  InternetExplorerIntegrationLocalFileShowContextMenu
  InternetExplorerIntegrationLocalMhtFileAllowed
  InternetExplorerIntegrationZoneIdentifierMhtFileAllowed
  RedirectSitesFromInternetExplorerPreventBHOInstall
  SendIntranetToInternetExplorer
S:
  InternetExplorerIntegrationCloudNeutralSitesReporting
  InternetExplorerIntegrationCloudSiteList
  InternetExplorerIntegrationCloudUserSitesReporting
  InternetExplorerIntegrationSiteList
L:
  InternetExplorerIntegrationLocalFileExtensionAllowList
I:
  InternetExplorerIntegrationLocalSiteListExpirationDays
  InternetExplorerIntegrationSiteListRefreshInterval
  NavigationDelayForInitialSiteListDownloadTimeout
Ire:
  RedirectSitesFromInternetExplorerRedirectMode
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
        Mode       = 'Mandatory'
        Remove     = $Text -eq $NotConfigured
        Value      = $null
    }
    if ($Definition -cmatch 'o' -or ($Mode -eq 'Recommended' -and $Definition -cmatch 'r')) { $Policy.Mode = 'Recommended' }
    if (-not $Policy.Remove) { $Policy.Value = ConvertTo-PolicyValue -Policy $Policy -Text $Text }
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

    Write-Output "[Info] Microsoft Edge policies: $Topic"

    foreach ($PolicyKey in $PolicyKeys) {
        $RootPath = "HKLM:\SOFTWARE\Policies\$PolicyKey"
        $BackupDone = $false
        Write-Output "[Info] Registry key: $RootPath"

        foreach ($Policy in $Plan) {
            $Name = $Policy.Name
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

    Write-Output '[Info] Done. Some settings need a restart of the browser. Check the result with edge://policy.'
    exit 0
}
catch {
    Write-Output "[Error] $($_.Exception.Message)"
    exit 1
}
#endregion
