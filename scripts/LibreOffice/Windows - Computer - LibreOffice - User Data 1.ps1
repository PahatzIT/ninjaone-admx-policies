<#
.SYNOPSIS
    Configures LibreOffice policies (computer): User Data 1.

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

.PARAMETER UseUserDataUseUserDataForDocumentProperties
    See the field description in NinjaOne.

.PARAMETER UseUserDataFinal
    See the field description in NinjaOne.

.PARAMETER UserNameGivenName
    See the field description in NinjaOne.

.PARAMETER UserNameFlags
    See the field description in NinjaOne.

.PARAMETER UserNameLastName
    See the field description in NinjaOne.

.PARAMETER UserNameFlags2
    See the field description in NinjaOne.

.PARAMETER UserNameInitials
    See the field description in NinjaOne.

.PARAMETER UserNameFlags3
    See the field description in NinjaOne.

.PARAMETER CompanyNameCompanyName
    See the field description in NinjaOne.

.PARAMETER CompanyNameFlags
    See the field description in NinjaOne.

.PARAMETER AddressStreet
    See the field description in NinjaOne.

.PARAMETER AddressFlags
    See the field description in NinjaOne.

.PARAMETER AddressCity
    See the field description in NinjaOne.

.PARAMETER AddressFlags2
    See the field description in NinjaOne.

.PARAMETER AddressState
    See the field description in NinjaOne.

.PARAMETER AddressFlags3
    See the field description in NinjaOne.

.PARAMETER AddressZIPCode
    See the field description in NinjaOne.

.PARAMETER AddressFlags4
    See the field description in NinjaOne.

.PARAMETER AddressCountry
    See the field description in NinjaOne.

.PARAMETER AddressFlags5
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
    .\Configure-Policy.ps1 -UseUserDataUseUserDataForDocumentProperties "Not Configured"
    Removes the policy of the field UseUserDataUseUserDataForDocumentProperties.
#>

[CmdletBinding()]
param (
    [string]$UseUserDataUseUserDataForDocumentProperties,
    [string]$UseUserDataFinal,
    [string]$UserNameGivenName,
    [string]$UserNameFlags,
    [string]$UserNameLastName,
    [string]$UserNameFlags2,
    [string]$UserNameInitials,
    [string]$UserNameFlags3,
    [string]$CompanyNameCompanyName,
    [string]$CompanyNameFlags,
    [string]$AddressStreet,
    [string]$AddressFlags,
    [string]$AddressCity,
    [string]$AddressFlags2,
    [string]$AddressState,
    [string]$AddressFlags3,
    [string]$AddressZIPCode,
    [string]$AddressFlags4,
    [string]$AddressCountry,
    [string]$AddressFlags5
)

$ErrorActionPreference = 'Stop'

$App = 'LibreOffice'
$Topic = 'User Data 1'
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
UseUserDataUseUserDataForDocumentProperties = Switch
  Enable | Software\Policies\LibreOffice\org.openoffice.Office.Common\Save\Document\UseUserData | Value | s:true
  Disable | Software\Policies\LibreOffice\org.openoffice.Office.Common\Save\Document\UseUserData | Value | s:false
UseUserDataFinal = Switch
  Enable | Software\Policies\LibreOffice\org.openoffice.Office.Common\Save\Document\UseUserData | Final | d:1
  Disable | Software\Policies\LibreOffice\org.openoffice.Office.Common\Save\Document\UseUserData | Final | d:0
UserNameGivenName = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | Value | String
UserNameFlags = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\givenname | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe givenname
UserNameLastName = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | Value | String
UserNameFlags2 = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\sn | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe sn
UserNameInitials = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | Value | String
UserNameFlags3 = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\initials | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe initials
CompanyNameCompanyName = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | Value | String
CompanyNameFlags = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\o | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe o
AddressStreet = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | Value | String
AddressFlags = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\street | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe street
AddressCity = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | Value | String
AddressFlags2 = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\l | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe l
AddressState = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | Value | String
AddressFlags3 = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\st | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe st
AddressZIPCode = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | Value | String
AddressFlags4 = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\postalcode | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe postalcode
AddressCountry = Text
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | Value | String
AddressFlags5 = Choice
  Value | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | Dummy | DWord
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | Final | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | External | d:0
  0 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | ExternalBackend | x
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | Final | d:1
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | External | d:0
  1 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | ExternalBackend | x
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | Final | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | External | d:1
  2 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | ExternalBackend | s:com.sun.star.configuration.backend.LdapUserProfileBe
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | Final | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | External | d:1
  3 | Software\Policies\LibreOffice\org.openoffice.UserProfile\Data\c | ExternalBackend | s:com.sun.star.configuration.backend.WinUserInfoBe c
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
