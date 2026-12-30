<#
.SYNOPSIS
    Creates one import file for NinjaOne from the scripts of this repository.

.DESCRIPTION
    Collects the scripts of the selected categories with name, description,
    category and fields in one JSON file. The importer
    (tools/ninjaone-ui-importer.js) reads this file.

    Script names can get a prefix and the log folder can be changed. The
    files in the repository stay untouched.

.PARAMETER Category
    Categories to include, for example 'Computer', 'MS Word' or 'Edge'.
    Use -List to see all of them.

.PARAMETER All
    Includes all categories.

.PARAMETER List
    Only shows the available categories.

.PARAMETER NamePrefix
    Text in front of every script name, for example 'Contoso - '.

.PARAMETER LogFolderName
    Folder below C:\Windows\Logs for the backups of old values.

.PARAMETER OutputPath
    Path of the new file.

.NOTES
    Author:     Nico Pahatz (gipahani)
    Version:    26.12.1
    Created:    2026-12-30
    Updated:    2026-12-30
    Company:    PahatzIT e.U.

.CHANGELOG
    2026-12-30 - 26.12.1 - Initial version of the script.

.EXAMPLES
    .\tools\New-ImportBundle.ps1 -List
    Shows all categories.

    .\tools\New-ImportBundle.ps1 -Category 'Computer', 'Edge' -NamePrefix 'Contoso - ' -LogFolderName 'Contoso'
    Creates an import file with two categories and own names.
#>

[CmdletBinding()]
param (
    [string[]]$Category,
    [switch]$All,
    [switch]$List,
    [string]$NamePrefix = '',
    [string]$LogFolderName = 'NinjaOne-ADMX-Policies',
    [string]$OutputPath
)

$ErrorActionPreference = 'Stop'

$DefaultLogFolderName = 'NinjaOne-ADMX-Policies'
$MaximumNameLength = 150
$Root = Split-Path -Path $PSScriptRoot -Parent
if (-not $OutputPath) { $OutputPath = Join-Path $Root 'import-bundle.json' }

function Get-Text {
    # Reads a UTF-8 file without changing it.
    param ([string]$Path)

    return [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
}

$Index = Get-Text -Path (Join-Path $Root 'index.json') | ConvertFrom-Json
$Prefix = $Index.categoryPrefix
$Available = @($Index.categories | ForEach-Object { $_.category.Substring($Prefix.Length) })

if ($List -or (-not $All -and -not $Category)) {
    Write-Output '[Info] Available categories:'
    $Index.categories | ForEach-Object { [pscustomobject]@{ Category = $_.category.Substring($Prefix.Length); Scripts = $_.scripts; Fields = $_.fields } } | Format-Table -AutoSize | Out-String -Width 100
    return
}

if ($LogFolderName -notmatch '^[A-Za-z0-9][A-Za-z0-9 _.-]{0,60}$') { throw 'LogFolderName may only contain letters, digits, spaces and _ . -' }
if ($NamePrefix -match '[&|;$<>!`]') { throw 'NamePrefix contains a character that is not allowed.' }
$Unknown = @($Category | Where-Object { $_ -and $_ -notin $Available })
if ($Unknown.Count -gt 0) { throw "Unknown category: $($Unknown -join ', '). Use -List." }

$Selected = @($Index.categories | Where-Object { $All -or $_.category.Substring($Prefix.Length) -in $Category })
$Scripts = foreach ($Entry in $Selected) {
    $Manifest = Get-Text -Path (Join-Path $Root $Entry.manifest) | ConvertFrom-Json
    foreach ($Script in $Manifest.scripts) {
        $Name = "$NamePrefix$($Script.name)"
        if ($Name.Length -gt $MaximumNameLength) { throw "Name is longer than $MaximumNameLength characters: $Name" }
        [pscustomobject]@{
            name        = $Name
            category    = $Manifest.category
            description = $Script.description.Replace($DefaultLogFolderName, $LogFolderName)
            code        = (Get-Text -Path (Join-Path $Root $Script.file)).Replace("`r`n", "`n").Replace($DefaultLogFolderName, $LogFolderName)
            variables   = @($Script.variables)
        }
    }
}

$Bundle = [pscustomobject]@{ schema = 1; version = $Index.version; scripts = @($Scripts) }
$Json = $Bundle | ConvertTo-Json -Depth 8 -Compress
[IO.File]::WriteAllText($OutputPath, $Json, (New-Object Text.UTF8Encoding($false)))
Write-Output "[Info] $(@($Scripts).Count) scripts in $($Selected.Count) categories saved: $OutputPath"
