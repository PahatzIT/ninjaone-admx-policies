<#
.SYNOPSIS
    Configures Chromium browser policies: Extensions.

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

.PARAMETER BlockExternalExtensions
    See the field description in NinjaOne.

.PARAMETER ExtensionAllowedTypes
    See the field description in NinjaOne.

.PARAMETER ExtensionDeveloperModeSettings
    See the field description in NinjaOne.

.PARAMETER ExtensionExtendedBackgroundLifetimeForPortConnectionsToUrls
    See the field description in NinjaOne.

.PARAMETER ExtensionForceInstallWithSearchOrNewTabOverridesEnabled
    See the field description in NinjaOne.

.PARAMETER ExtensionInstallAllowlist
    See the field description in NinjaOne.

.PARAMETER ExtensionInstallBlocklist
    See the field description in NinjaOne.

.PARAMETER ExtensionInstallForcelist
    See the field description in NinjaOne.

.PARAMETER ExtensionInstallSources
    See the field description in NinjaOne.

.PARAMETER ExtensionInstallTypeBlocklist
    See the field description in NinjaOne.

.PARAMETER ExtensionReviewPromptsEnabled
    See the field description in NinjaOne.

.PARAMETER ExtensionSettings
    See the field description in NinjaOne.

.PARAMETER ExtensionUnpublishedAvailability
    See the field description in NinjaOne.

.PARAMETER NativeHostsExecutablesLaunchDirectly
    See the field description in NinjaOne.

.PARAMETER NativeMessagingAllowlist
    See the field description in NinjaOne.

.PARAMETER NativeMessagingBlocklist
    See the field description in NinjaOne.

.PARAMETER NativeMessagingUserLevelHosts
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
    .\Configure-Browser.ps1 -BlockExternalExtensions "Not Configured"
    Removes the policy BlockExternalExtensions.
#>

[CmdletBinding()]
param (
    [string]$BlockExternalExtensions,
    [string]$ExtensionAllowedTypes,
    [string]$ExtensionDeveloperModeSettings,
    [string]$ExtensionExtendedBackgroundLifetimeForPortConnectionsToUrls,
    [string]$ExtensionForceInstallWithSearchOrNewTabOverridesEnabled,
    [string]$ExtensionInstallAllowlist,
    [string]$ExtensionInstallBlocklist,
    [string]$ExtensionInstallForcelist,
    [string]$ExtensionInstallSources,
    [string]$ExtensionInstallTypeBlocklist,
    [string]$ExtensionReviewPromptsEnabled,
    [string]$ExtensionSettings,
    [string]$ExtensionUnpublishedAvailability,
    [string]$NativeHostsExecutablesLaunchDirectly,
    [string]$NativeMessagingAllowlist,
    [string]$NativeMessagingBlocklist,
    [string]$NativeMessagingUserLevelHosts
)

$ErrorActionPreference = 'Stop'

$Topic = 'Extensions'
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
  BlockExternalExtensions
  NativeHostsExecutablesLaunchDirectly
  NativeMessagingUserLevelHosts
L:
  ExtensionAllowedTypes
  ExtensionExtendedBackgroundLifetimeForPortConnectionsToUrls
  ExtensionInstallSources
  ExtensionInstallTypeBlocklist
  NativeMessagingAllowlist
  NativeMessagingBlocklist
Ie:
  ExtensionDeveloperModeSettings
Bmx:
  ExtensionForceInstallWithSearchOrNewTabOverridesEnabled
Lx:
  ExtensionInstallAllowlist
  ExtensionInstallBlocklist
Lmx:
  ExtensionInstallForcelist
Bx:
  ExtensionReviewPromptsEnabled
Jmx:
  ExtensionSettings
Ixe:
  ExtensionUnpublishedAvailability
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
            if ($Policy.Name -match '^ExtensionInstall(Force|Block|Allow)list$') {
                $Items = @($Items | ForEach-Object { ConvertTo-ExtensionEntry -PolicyName $Policy.Name -Text $_ })
            }
            return , $Items
        }
        'S' { return $Text }
    }
}

function ConvertTo-ExtensionEntry {
    # Accepts an extension ID, ID;URL or a link to the Chrome or Edge store.
    param ([string]$PolicyName, [string]$Text)

    if ($Text -eq '*' -and $PolicyName -eq 'ExtensionInstallBlocklist') { return $Text }
    if ($Text -cnotmatch '(?<![a-z0-9])([a-p]{32})(?![a-z0-9])') {
        $Problems.Add("$PolicyName`: '$Text' contains no valid extension ID (32 letters, a to p).")
        return
    }
    $Id = $Matches[1]
    if ($PolicyName -ne 'ExtensionInstallForcelist') { return $Id }
    if ($Text -match ';(https?://\S+)$') { return "$Id;$($Matches[1])" }
    if ($Text -match 'microsoftedge\.microsoft\.com') {
        return "$Id;https://edge.microsoft.com/extensionwebstorebase/v1/crx"
    }
    return "$Id;https://clients2.google.com/service/update2/crx"
}

function Test-ManagedDevice {
    # Some policies are ignored on devices without domain, Entra ID or MDM.
    try { if ((Get-CimInstance -ClassName Win32_ComputerSystem).PartOfDomain) { return $true } } catch { $null = $_ }
    if (@(Get-ChildItem -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\CloudDomainJoin\JoinInfo' -ErrorAction SilentlyContinue).Count -gt 0) { return $true }
    return @(Get-ChildItem -Path 'HKLM:\SOFTWARE\Microsoft\Enrollments' -ErrorAction SilentlyContinue |
            ForEach-Object { Get-ItemProperty -Path $_.PSPath -ErrorAction SilentlyContinue } |
            Where-Object { $_.EnrollmentState -eq 1 -and $_.ProviderID -and $_.UPN }).Count -gt 0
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


$Definition = ''
foreach ($Entry in ($PolicyCatalogText -split '\s+' | Where-Object { $_ })) {
    if ($Entry.EndsWith(':')) { $Definition = $Entry.TrimEnd(':'); continue }

    $Text = Get-FieldValue -Name $Entry -BoundParameters $PSBoundParameters
    if (-not $Text) { continue }

    $Policy = [pscustomobject]@{
        Name       = $Entry
        Type       = $Definition.Substring(0, 1)
        IsDropdown = $Definition -cmatch 'e'
        IsManaged  = $Definition -cmatch 'm'
        NotForEdge = $Definition -cmatch 'x'
        EdgeFixed  = $Definition -cmatch 'y'
        IsFolder   = $Definition -cmatch 'd'
        Folder     = $null
        Mode       = 'Mandatory'
        Remove     = $Text -eq $NotConfigured
        Value      = $null
    }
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

    $Managed = @($Plan | Where-Object { $_.IsManaged -and -not $_.Remove -and $_.Name -ne 'ExtensionInstallForcelist' } | ForEach-Object { $_.Name })
    if ($Managed.Count -gt 0 -and -not (Test-ManagedDevice)) {
        Write-Output "[Warning] This device is not joined to a domain or Entra ID and has no MDM. The browser can ignore: $($Managed -join ', ')"
    }
    Write-Output '[Info] Done. Some settings need a restart of the browser. Check the result with the policy page, for example edge://policy or chrome://policy.'
    exit 0
}
catch {
    Write-Output "[Error] $($_.Exception.Message)"
    exit 1
}
#endregion
