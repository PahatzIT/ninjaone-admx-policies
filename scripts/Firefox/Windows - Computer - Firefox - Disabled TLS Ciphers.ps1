<#
.SYNOPSIS
    Configures Mozilla Firefox policies: Disabled TLS Ciphers.

.DESCRIPTION
    Sets Mozilla Firefox policies in the registry. This script only
    touches the policies listed below.
    Every field is named like the official policy, without separators:
    HomepageURL is the policy Homepage > URL.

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

.PARAMETER DisabledCiphersTLSAES128GCMSHA256
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSAES256GCMSHA384
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSCHACHA20POLY1305SHA256
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSDHERSAWITHAES128CBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSDHERSAWITHAES256CBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHEECDSAWITHAES128CBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHEECDSAWITHAES128GCMSHA256
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHEECDSAWITHAES256CBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHEECDSAWITHAES256GCMSHA384
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHEECDSAWITHCHACHA20POLY1305SHA256
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHERSAWITHAES128CBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHERSAWITHAES128GCMSHA256
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHERSAWITHAES256CBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHERSAWITHAES256GCMSHA384
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSECDHERSAWITHCHACHA20POLY1305SHA256
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSRSAWITH3DESEDECBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSRSAWITHAES128CBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSRSAWITHAES128GCMSHA256
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSRSAWITHAES256CBCSHA
    See the field description in NinjaOne.

.PARAMETER DisabledCiphersTLSRSAWITHAES256GCMSHA384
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
    .\Configure-Browser.ps1 -DisabledCiphersTLSAES128GCMSHA256 "Not Configured"
    Removes the policy DisabledCiphersTLSAES128GCMSHA256.
#>

[CmdletBinding()]
param (
    [string]$DisabledCiphersTLSAES128GCMSHA256,
    [string]$DisabledCiphersTLSAES256GCMSHA384,
    [string]$DisabledCiphersTLSCHACHA20POLY1305SHA256,
    [string]$DisabledCiphersTLSDHERSAWITHAES128CBCSHA,
    [string]$DisabledCiphersTLSDHERSAWITHAES256CBCSHA,
    [string]$DisabledCiphersTLSECDHEECDSAWITHAES128CBCSHA,
    [string]$DisabledCiphersTLSECDHEECDSAWITHAES128GCMSHA256,
    [string]$DisabledCiphersTLSECDHEECDSAWITHAES256CBCSHA,
    [string]$DisabledCiphersTLSECDHEECDSAWITHAES256GCMSHA384,
    [string]$DisabledCiphersTLSECDHEECDSAWITHCHACHA20POLY1305SHA256,
    [string]$DisabledCiphersTLSECDHERSAWITHAES128CBCSHA,
    [string]$DisabledCiphersTLSECDHERSAWITHAES128GCMSHA256,
    [string]$DisabledCiphersTLSECDHERSAWITHAES256CBCSHA,
    [string]$DisabledCiphersTLSECDHERSAWITHAES256GCMSHA384,
    [string]$DisabledCiphersTLSECDHERSAWITHCHACHA20POLY1305SHA256,
    [string]$DisabledCiphersTLSRSAWITH3DESEDECBCSHA,
    [string]$DisabledCiphersTLSRSAWITHAES128CBCSHA,
    [string]$DisabledCiphersTLSRSAWITHAES128GCMSHA256,
    [string]$DisabledCiphersTLSRSAWITHAES256CBCSHA,
    [string]$DisabledCiphersTLSRSAWITHAES256GCMSHA384
)

$ErrorActionPreference = 'Stop'

$Topic = 'Disabled TLS Ciphers'
$LogFolder = Join-Path $env:SystemRoot 'Logs\NinjaOne-ADMX-Policies'
$NotConfigured = 'Not Configured'

# Registry keys below HKLM:\SOFTWARE\Policies
$BrowserKeys = [ordered]@{
    'Firefox' = @('Mozilla\Firefox')
}

# Policies of this script. Format: Type[Flags]: Name Name Name
# Types: B = Boolean, I = Integer, S = Text, J = JSON text, L = List
# Flags: r = can be mandatory or recommended, o = only recommended,
#        m = needs a managed device, e = fixed values from a dropdown
$PolicyCatalogText = @'
B:
  DisabledCiphers\TLS_AES_128_GCM_SHA256
  DisabledCiphers\TLS_AES_256_GCM_SHA384
  DisabledCiphers\TLS_CHACHA20_POLY1305_SHA256
  DisabledCiphers\TLS_DHE_RSA_WITH_AES_128_CBC_SHA
  DisabledCiphers\TLS_DHE_RSA_WITH_AES_256_CBC_SHA
  DisabledCiphers\TLS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA
  DisabledCiphers\TLS_ECDHE_ECDSA_WITH_AES_128_GCM_SHA256
  DisabledCiphers\TLS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA
  DisabledCiphers\TLS_ECDHE_ECDSA_WITH_AES_256_GCM_SHA384
  DisabledCiphers\TLS_ECDHE_ECDSA_WITH_CHACHA20_POLY1305_SHA256
  DisabledCiphers\TLS_ECDHE_RSA_WITH_AES_128_CBC_SHA
  DisabledCiphers\TLS_ECDHE_RSA_WITH_AES_128_GCM_SHA256
  DisabledCiphers\TLS_ECDHE_RSA_WITH_AES_256_CBC_SHA
  DisabledCiphers\TLS_ECDHE_RSA_WITH_AES_256_GCM_SHA384
  DisabledCiphers\TLS_ECDHE_RSA_WITH_CHACHA20_POLY1305_SHA256
  DisabledCiphers\TLS_RSA_WITH_3DES_EDE_CBC_SHA
  DisabledCiphers\TLS_RSA_WITH_AES_128_CBC_SHA
  DisabledCiphers\TLS_RSA_WITH_AES_128_GCM_SHA256
  DisabledCiphers\TLS_RSA_WITH_AES_256_CBC_SHA
  DisabledCiphers\TLS_RSA_WITH_AES_256_GCM_SHA384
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
            $Problems.Add("$($Policy.Field): '$Text' is not valid. Use Enable or Disable.")
        }
        'I' {
            $Number = 0
            if ([int]::TryParse($Text, [ref]$Number) -and $Number -ge 0) { return $Number }
            $Problems.Add("$($Policy.Field): '$Text' is not a whole number.")
        }
        'J' {
            try { $null = $Text | ConvertFrom-Json; if ($Text -match '^\s*[\[{]') { return $Text } } catch { $null = $_ }
            $Problems.Add("$($Policy.Field): the value is not valid JSON.")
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

function Remove-EmptyKey {
    # Removes empty subkeys, because Firefox would read them as a setting.
    param ([string]$Path, [string]$RootPath)

    while ($Path.Length -gt $RootPath.Length -and (Test-Path -Path $Path)) {
        $Key = Get-Item -Path $Path
        if ($Key.ValueCount -gt 0 -or $Key.SubKeyCount -gt 0) { return }
        Remove-Item -Path $Path -Force
        $Path = $Path.Substring(0, $Path.LastIndexOf('\'))
    }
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

$PolicyKeys = @($BrowserKeys.Values | ForEach-Object { $_ })

$Definition = ''
foreach ($Entry in ($PolicyCatalogText -split '\s+' | Where-Object { $_ })) {
    if ($Entry.EndsWith(':')) { $Definition = $Entry.TrimEnd(':'); continue }

    $Field = $Entry -replace '[\\_#]', ''
    $Text = Get-FieldValue -Name $Field -BoundParameters $PSBoundParameters
    if (-not $Text) { continue }

    $Policy = [pscustomobject]@{
        Field      = $Field
        Name       = $Entry.Split('\')[-1]
        SubKey     = $Entry.Substring(0, [Math]::Max(0, $Entry.LastIndexOf('\') + 1)).TrimEnd('\')
        Type       = $Definition.Substring(0, 1)
        IsDropdown = $Definition -cmatch 'e'
        Mode       = 'Mandatory'
        Remove     = $Text -eq $NotConfigured
        Value      = $null
    }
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

    Write-Output "[Info] Mozilla Firefox policies: $Topic"

    foreach ($PolicyKey in $PolicyKeys) {
        $RootPath = "HKLM:\SOFTWARE\Policies\$PolicyKey"
        $BackupDone = $false
        Write-Output "[Info] Registry key: $RootPath"

        foreach ($Policy in $Plan) {
            $Name = $Policy.Name
            $TargetPath = "$RootPath\$($Policy.SubKey)".TrimEnd('\')
            $InOther = $false

            # Unchanged values stay untouched, so nothing is reinstalled.
            $IsUnchanged = if ($Policy.Remove) { -not $InOther -and -not (Test-PolicyExists -Path $TargetPath -Name $Name) }
            else { -not $InOther -and (Test-PolicyValue -Path $TargetPath -Policy $Policy) }
            if ($IsUnchanged) {
                Write-Output "[Unchanged] $($Policy.Field)"
                continue
            }

            if (-not $BackupDone) { Backup-BrowserPolicy -PolicyKey $PolicyKey; $BackupDone = $true }

            if ($Policy.Remove) {
                Remove-PolicyValue -Path $TargetPath -Name $Name
                Remove-EmptyKey -Path $TargetPath -RootPath $RootPath
                Write-Output "[Removed] $($Policy.Field)"
                continue
            }
            if (-not (Test-PolicyValue -Path $TargetPath -Policy $Policy)) {
                Remove-PolicyValue -Path $TargetPath -Name $Name
                Set-PolicyValue -Path $TargetPath -Policy $Policy
            }
            Write-Output "[Set] $($Policy.Field) = $(@($Policy.Value) -join ', ')"
        }
    }

    Write-Output '[Info] Done. Some settings need a restart of the browser. Check the result with about:policies.'
    exit 0
}
catch {
    Write-Output "[Error] $($_.Exception.Message)"
    exit 1
}
#endregion
