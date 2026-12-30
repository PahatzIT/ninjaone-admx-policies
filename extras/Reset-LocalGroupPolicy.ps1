<#
.SYNOPSIS
    Resets the local group policy (LGPO.exe imports) to Not Configured.

.DESCRIPTION
    Reverts all registry based settings of the local group policy, for
    example settings that were imported with LGPO.exe:
      1. Reads the settings from the local Registry.pol files.
      2. Saves the files and a list of all settings as a backup.
      3. Removes the Registry.pol files and runs gpupdate.
      4. Removes values that are still left in the registry, for the
         computer, all user profiles and new users. Only values that are
         identical to the old policy are removed.

    This affects the whole local group policy, not only one import. Domain
    policies are applied again at the end. LGPO.exe is not needed.

    Not included: security settings (password rules, lockout, security
    options) and audit settings. Windows has no "Not Configured" for them,
    they keep their current value.

    Restore: copy the files from the backup folder back to
    C:\Windows\System32\GroupPolicy and run gpupdate /force.

.PARAMETER Mode
    Report: only shows what would be reset, nothing is changed (default).
    Reset:  resets the local group policy.

.NOTES
    Author:     Nico Pahatz (gipahani)
    Version:    26.12.1
    Created:    2026-12-29
    Updated:    2026-12-29
    Company:    PahatzIT e.U.

.CHANGELOG
    2026-12-29 - 26.12.1 - Initial version of the script.

.EXAMPLES
    .\Reset-LocalGroupPolicy.ps1
    Shows all settings of the local group policy.

    .\Reset-LocalGroupPolicy.ps1 -Mode Reset
    Resets the local group policy to Not Configured.
#>

[CmdletBinding()]
param (
    [string]$Mode = $env:mode
)

$ErrorActionPreference = 'Stop'

# A 32-bit PowerShell only reaches the real System32 folder with Sysnative.
$System32 = if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) { Join-Path $env:SystemRoot 'Sysnative' } else { Join-Path $env:SystemRoot 'System32' }
$PolicyFolder = Join-Path $System32 'GroupPolicy'
$LogFolder = Join-Path $env:SystemRoot 'Logs\NinjaOne-ADMX-Policies'
$BackupFolder = Join-Path $LogFolder "LocalPolicyBackup_$(Get-Date -Format 'yyyyMMdd_HHmmss')"

#region Read Registry.pol
function ConvertFrom-PolicyData {
    # Converts the raw bytes of a policy value into a comparable text.
    param ([int]$Type, [byte[]]$Bytes)

    switch ($Type) {
        { $_ -in 1, 2 } { return [Text.Encoding]::Unicode.GetString($Bytes).TrimEnd([char]0) }
        4 { if ($Bytes.Count -ge 4) { return "$([BitConverter]::ToUInt32($Bytes, 0))" } }
        7 { return ([Text.Encoding]::Unicode.GetString($Bytes).TrimEnd([char]0) -split [char]0) -join "`n" }
        11 { if ($Bytes.Count -ge 8) { return "$([BitConverter]::ToUInt64($Bytes, 0))" } }
    }
    return [Convert]::ToBase64String($Bytes)
}

function Read-PolicyFile {
    # Returns all entries of a Registry.pol file: [key;value;type;size;data]
    param ([string]$Path, [string]$Scope)

    if (-not (Test-Path -LiteralPath $Path)) { return }
    $Bytes = [IO.File]::ReadAllBytes($Path)
    if ($Bytes.Count -lt 8 -or [Text.Encoding]::ASCII.GetString($Bytes, 0, 4) -ne 'PReg') { throw "$Path is not a valid policy file. Nothing was changed." }

    $TypeNames = @{ 0 = 'None'; 1 = 'String'; 2 = 'ExpandString'; 3 = 'Binary'; 4 = 'DWord'; 7 = 'MultiString'; 11 = 'QWord' }
    $Position = 8
    while ($Position -lt $Bytes.Count) {
        $Position += 2
        $Texts = foreach ($Part in 1..2) {
            $Start = $Position
            while ([BitConverter]::ToUInt16($Bytes, $Position) -ne 0) { $Position += 2 }
            [Text.Encoding]::Unicode.GetString($Bytes, $Start, $Position - $Start)
            $Position += 4
        }
        $Type = [BitConverter]::ToInt32($Bytes, $Position)
        $Size = [BitConverter]::ToInt32($Bytes, $Position + 6)
        $Position += 12
        $Data = New-Object byte[] $Size
        [Array]::Copy($Bytes, $Position, $Data, 0, $Size)
        $Position += $Size + 2
        [pscustomobject]@{
            Scope = $Scope; Key = $Texts[0]; ValueName = $Texts[1]
            Type = $TypeNames[$Type]; Data = ConvertFrom-PolicyData -Type $Type -Bytes $Data
        }
    }
}
#endregion

#region Registry access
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

function Remove-RegistryEntry {
    param ([string]$Key, [string]$ValueName)

    $SubKey = $RegistryRoot.OpenSubKey("$KeyPrefix$Key", $true)
    if ($null -eq $SubKey) { return }
    try { $SubKey.DeleteValue($ValueName, $false) } finally { $SubKey.Dispose() }
}
#endregion

#region Functions
function ConvertTo-CompareText {
    # Same text format as ConvertFrom-PolicyData, for values of the registry.
    param ([string]$Type, $Data)

    switch ($Type) {
        'DWord' { $Number = [long]$Data; if ($Number -lt 0) { $Number += 4294967296 }; return "$Number" }
        'QWord' { return "$([BitConverter]::ToUInt64([BitConverter]::GetBytes([long]$Data), 0))" }
        'MultiString' { return @($Data) -join "`n" }
        { $_ -in 'Binary', 'None' } { return [Convert]::ToBase64String([byte[]]$Data) }
    }
    return "$Data"
}

function Remove-LeftoverValue {
    # Removes values that still have exactly the content of the old policy.
    param ([object[]]$Entries, [string]$Label)

    $Removed = 0
    foreach ($Entry in $Entries) {
        $Current = Get-RegistryEntry -Key $Entry.Key -ValueName $Entry.ValueName
        if ($null -eq $Current -or $Current.Type -ne $Entry.Type) { continue }
        if ((ConvertTo-CompareText -Type $Current.Type -Data $Current.Data) -cne $Entry.Data) { continue }
        Remove-RegistryEntry -Key $Entry.Key -ValueName $Entry.ValueName
        $Removed++
    }
    Write-Output "[Info] ${Label}: $Removed leftover values removed."
}

function Update-GroupPolicy {
    # The "n" answers a possible question about a restart or sign-out.
    $Process = Start-Process -FilePath "$System32\cmd.exe" -ArgumentList '/c', 'echo n| gpupdate.exe /target:computer /force /wait:300' -Wait -PassThru -WindowStyle Hidden
    if ($Process.ExitCode -ne 0) { Write-Output "[Warning] gpupdate returned exit code $($Process.ExitCode)." }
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

#region Main
$Mutex = $null
$HasMutex = $false
try {
    if (-not $Mode) { $Mode = 'Report' }
    if ($Mode -notin 'Report', 'Reset') { throw "Mode: '$Mode' is not valid. Use Report or Reset." }

    $Identity = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
    if (-not $Identity.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw 'Administrator rights are required. Run the script as System. Nothing was changed.'
    }

    $MachineFile = Join-Path $PolicyFolder 'Machine\Registry.pol'
    $UserFile = Join-Path $PolicyFolder 'User\Registry.pol'
    $Entries = @(Read-PolicyFile -Path $MachineFile -Scope 'Computer') + @(Read-PolicyFile -Path $UserFile -Scope 'User')

    if ($Entries.Count -eq 0) {
        Write-Output '[Info] The local group policy contains no registry based settings. Nothing to do.'
        exit 0
    }

    $null = New-Item -Path $BackupFolder -ItemType Directory -Force
    $Entries | Export-Csv -Path (Join-Path $BackupFolder 'Settings.csv') -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    $Entries | Group-Object -Property Scope | ForEach-Object { Write-Output "[Info] $($_.Name): $($_.Count) settings in the local group policy." }
    Write-Output "[Info] List of all settings: $BackupFolder\Settings.csv"

    if ($Mode -eq 'Report') {
        Write-Output '[Info] Report only, nothing was changed. Use the mode Reset to reset these settings.'
        exit 0
    }

    # The same lock as in the user policy scripts, because profiles are loaded.
    $Mutex = New-Object System.Threading.Mutex($false, 'Global\NinjaOne-ADMX-Policies-UserPolicy')
    try { $HasMutex = $Mutex.WaitOne([TimeSpan]::FromMinutes(15)) } catch [System.Threading.AbandonedMutexException] { $HasMutex = $true }
    if (-not $HasMutex) { throw 'Another policy script is still running. Nothing was changed.' }

    Copy-Item -Path $PolicyFolder -Destination $BackupFolder -Recurse -Force
    foreach ($Name in 'Machine', 'User') {
        $Source = Join-Path $PolicyFolder "$Name\Registry.pol"
        $Copy = Join-Path $BackupFolder "GroupPolicy\$Name\Registry.pol"
        if (-not (Test-Path -LiteralPath $Source)) { continue }
        if (-not (Test-Path -LiteralPath $Copy) -or (Get-FileHash -LiteralPath $Source).Hash -ne (Get-FileHash -LiteralPath $Copy).Hash) { throw 'The backup failed. Nothing was changed.' }
    }
    Write-Output "[Info] Backup: $BackupFolder\GroupPolicy"

    foreach ($File in $MachineFile, $UserFile) { if (Test-Path -LiteralPath $File) { Remove-Item -LiteralPath $File -Force } }
    Write-Output '[Info] Registry.pol removed, updating the group policy.'
    Update-GroupPolicy

    # Entries like **del.Name are commands and no real values.
    $Values = @($Entries | Where-Object { $_.ValueName -and $_.ValueName -notlike '`*`**' })
    $MachineValues = @($Values | Where-Object { $_.Scope -eq 'Computer' })
    $UserValues = @($Values | Where-Object { $_.Scope -eq 'User' })
    $Failed = 0

    $RegistryRoot = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', 'Registry64')
    $KeyPrefix = ''
    Remove-LeftoverValue -Entries $MachineValues -Label 'Computer'

    if ($UserValues.Count -gt 0) {
        $RegistryRoot = [Microsoft.Win32.RegistryKey]::OpenBaseKey('Users', 'Registry64')
        $LoadedSids = @($RegistryRoot.GetSubKeyNames())
        foreach ($UserHive in Get-UserHive) {
            $MountName = $UserHive.Sid
            $IsMounted = $false
            try {
                if (-not $UserHive.Sid -or $LoadedSids -notcontains $UserHive.Sid) {
                    if (-not (Test-Path -LiteralPath $UserHive.File)) { continue }
                    $MountName = "AdmxPolicies_$PID"
                    if ((Invoke-RegCommand -Arguments 'load', "HKU\$MountName", "`"$($UserHive.File)`"") -ne 0) { throw 'the profile could not be loaded, it may be in use.' }
                    $IsMounted = $true
                }
                $KeyPrefix = "$MountName\"
                Remove-LeftoverValue -Entries $UserValues -Label $UserHive.Label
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
    }

    # Applies domain policies again that had the same value.
    Update-GroupPolicy
    if ($Failed -gt 0) { throw "$Failed profiles could not be processed. See the warnings above." }
    Write-Output '[Info] Done. The local group policy is Not Configured. A restart is recommended.'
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
