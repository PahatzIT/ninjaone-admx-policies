<#
.SYNOPSIS
    Configures Office policies (user): Language Preferences General.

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

.PARAMETER NotifyUsersIfTheyDoNotHaveProofingToolsForALanguageTheyUse
    See the field description in NinjaOne.

.PARAMETER AllowUsersWhoArentAdminsToInstallLanguageAccessoryPacks
    See the field description in NinjaOne.

.PARAMETER ChangeOrDeleteLinkToLanguagePackDownloadSite
    See the field description in NinjaOne.

.PARAMETER ChangeOrDeleteLinkToTheProofingToolsDownloadSite
    See the field description in NinjaOne.

.PARAMETER DisplayMenusAndDialogBoxesIn
    See the field description in NinjaOne.

.PARAMETER DisplayHelpIn
    See the field description in NinjaOne.

.PARAMETER TurnOffComingSoon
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
    .\Configure-Policy.ps1 -NotifyUsersIfTheyDoNotHaveProofingToolsForALanguageTheyUse "Not Configured"
    Removes the policy of the field NotifyUsersIfTheyDoNotHaveProofingToolsForALanguageTheyUse.
#>

[CmdletBinding()]
param (
    [string]$NotifyUsersIfTheyDoNotHaveProofingToolsForALanguageTheyUse,
    [string]$AllowUsersWhoArentAdminsToInstallLanguageAccessoryPacks,
    [string]$ChangeOrDeleteLinkToLanguagePackDownloadSite,
    [string]$ChangeOrDeleteLinkToTheProofingToolsDownloadSite,
    [string]$DisplayMenusAndDialogBoxesIn,
    [string]$DisplayHelpIn,
    [string]$TurnOffComingSoon
)

$ErrorActionPreference = 'Stop'

$App = 'Office'
$Topic = 'Language Preferences General'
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
NotifyUsersIfTheyDoNotHaveProofingToolsForALanguageTheyUse = Switch
  Enable | software\policies\microsoft\office\16.0\common\languageresources | disableproofingtoolsadvertisement | d:0
  Disable | software\policies\microsoft\office\16.0\common\languageresources | disableproofingtoolsadvertisement | d:1
AllowUsersWhoArentAdminsToInstallLanguageAccessoryPacks = Switch
  Enable | software\policies\microsoft\office\16.0\common\languageresources | allownonadminuserinstalllanguages | d:1
  Disable | software\policies\microsoft\office\16.0\common\languageresources | allownonadminuserinstalllanguages | d:0
ChangeOrDeleteLinkToLanguagePackDownloadSite = Text
  Enable | software\policies\microsoft\office\16.0\common\languageresources | disablelanguagepackdownload | d:0
  Disable | software\policies\microsoft\office\16.0\common\languageresources | disablelanguagepackdownload | d:1
  Value | software\policies\microsoft\office\16.0\common\languageresources | languagepackdownloadaddress | ExpandString
ChangeOrDeleteLinkToTheProofingToolsDownloadSite = Text
  Enable | software\policies\microsoft\office\16.0\common\languageresources | disableproofingtoolsdownload | d:0
  Disable | software\policies\microsoft\office\16.0\common\languageresources | disableproofingtoolsdownload | d:1
  Value | software\policies\microsoft\office\16.0\common\languageresources | proofingtoolsdownloadaddress | ExpandString
DisplayMenusAndDialogBoxesIn = Choice
  Value | software\policies\microsoft\office\16.0\common\languageresources | uilanguage | DWord
  0 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOn
  0 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:1
  0 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:x-none
  1078 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1078 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1078 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:af-ZA
  1052 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1052 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1052 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sq-AL
  1118 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1118 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1118 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:am-ET
  1025 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1025 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1025 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ar-SA
  1067 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1067 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1067 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:hy-AM
  1101 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1101 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1101 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:as-IN
  1068 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1068 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1068 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:az-Latn-AZ
  2117 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2117 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2117 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:bn-BD
  1093 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1093 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1093 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:bn-IN
  1069 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1069 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1069 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:eu-ES
  1059 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1059 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1059 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:be-BY
  5146 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  5146 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  5146 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:bs-Latn-BA
  1026 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1026 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1026 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:bg-BG
  1027 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1027 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1027 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ca-ES
  1170 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1170 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1170 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ku-Arab-IQ
  1116 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1116 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1116 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:chr-Cher-US
  2052 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2052 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2052 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:zh-CN
  1028 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1028 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1028 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:zh-TW
  1050 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1050 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1050 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:hr-HR
  1029 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1029 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1029 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:cs-CZ
  1030 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1030 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1030 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:da-DK
  1164 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1164 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1164 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:prs-AF
  1043 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1043 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1043 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:nl-NL
  1033 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1033 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1033 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:en-US
  1061 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1061 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1061 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:et-EE
  1124 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1124 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1124 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:fil-PH
  1035 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1035 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1035 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:fi-FI
  1036 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1036 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1036 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:fr-FR
  1110 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1110 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1110 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:gl-ES
  1079 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1079 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1079 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ka-GE
  1031 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1031 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1031 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:de-DE
  1032 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1032 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1032 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:el-GR
  1095 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1095 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1095 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:gu-IN
  1128 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1128 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1128 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ha-Latn-NG
  1037 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1037 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1037 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:he-IL
  1081 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1081 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1081 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:hi-IN
  1038 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1038 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1038 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:hu-HU
  1039 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1039 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1039 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:is-IS
  1136 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1136 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1136 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ig-NG
  1057 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1057 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1057 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:id-ID
  2141 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2141 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2141 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:iu-Latn-CA
  2108 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2108 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2108 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ga-IE
  1076 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1076 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1076 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:xh-ZA
  1077 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1077 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1077 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:zu-ZA
  1040 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1040 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1040 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:it-IT
  1041 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1041 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1041 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ja-JP
  1099 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1099 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1099 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:kn-IN
  1087 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1087 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1087 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:kk-KZ
  1107 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1107 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1107 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:km-KH
  1158 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1158 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1158 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:quc-Latn-GT
  1159 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1159 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1159 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:rw-RW
  1088 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1088 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1088 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ky-KG
  1089 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1089 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1089 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sw-KE
  1111 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1111 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1111 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:kok-IN
  1042 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1042 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1042 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ko-KR
  1062 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1062 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1062 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:lv-LV
  1063 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1063 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1063 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:lt-LT
  1134 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1134 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1134 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:lb-LU
  1086 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1086 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1086 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ms-MY
  1100 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1100 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1100 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ml-IN
  1082 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1082 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1082 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:mt-MT
  1153 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1153 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1153 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:mi-NZ
  1102 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1102 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1102 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:mr-IN
  1071 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1071 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1071 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:mk-MK
  1104 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1104 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1104 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:mn-MN
  1121 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1121 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1121 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ne-NP
  1044 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1044 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1044 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:nb-NO
  2068 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2068 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2068 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:nn-NO
  1096 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1096 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1096 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:or-IN
  1065 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1065 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1065 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:fa-IR
  1045 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1045 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1045 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:pl-PL
  1046 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1046 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1046 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:pt-BR
  2070 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2070 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2070 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:pt-PT
  1094 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1094 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1094 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:pa-IN
  2118 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2118 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2118 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:pa-Arab-PK
  3179 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  3179 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  3179 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:quz-PE
  1048 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1048 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1048 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ro-RO
  1049 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1049 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1049 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ru-RU
  1169 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1169 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1169 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:gd-GB
  3098 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  3098 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  3098 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sr-Cyrl-CS
  7194 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  7194 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  7194 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sr-Cyrl-BA
  2074 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2074 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2074 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sr-Latn-CS
  1132 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1132 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1132 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:nso-ZA
  1074 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1074 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1074 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:tn-ZA
  2137 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2137 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2137 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sd-Arab-PK
  1115 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1115 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1115 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:si-LK
  1051 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1051 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1051 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sk-SK
  1060 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1060 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1060 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sl-SI
  3082 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  3082 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  3082 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:es-ES
  1053 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1053 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1053 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:sv-SE
  1064 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1064 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1064 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:tg-Cyrl-TJ
  1097 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1097 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1097 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ta-IN
  1092 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1092 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1092 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:tt-RU
  1098 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1098 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1098 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:te-IN
  1054 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1054 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1054 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:th-TH
  1139 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1139 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1139 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ti-ET
  1055 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1055 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1055 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:tr-TR
  1090 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1090 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1090 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:tk-TM
  1058 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1058 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1058 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:uk-UA
  1056 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1056 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1056 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ur-PK
  1152 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1152 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1152 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ug-CN
  1091 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1091 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1091 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:uz-Latn-UZ
  2051 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  2051 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  2051 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:ca-ES-valencia
  1066 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1066 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1066 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:vi-VN
  1106 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1106 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1106 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:cy-GB
  1160 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1160 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1160 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:wo-SN
  1130 | software\policies\microsoft\office\16.0\common\languageresources | followsystemui | s:ExplicitOff
  1130 | software\policies\microsoft\office\16.0\common\languageresources | followsystemuilanguage | d:0
  1130 | software\policies\microsoft\office\16.0\common\languageresources | uilanguagetag | s:yo-NG
DisplayHelpIn = Choice
  Value | software\policies\microsoft\office\16.0\common\languageresources | helplanguage | DWord
  0 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:x-none
  1078 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:af-ZA
  1052 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sq-AL
  1118 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:am-ET
  1025 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ar-SA
  1067 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:hy-AM
  1101 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:as-IN
  1068 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:az-Latn-AZ
  2117 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:bn-BD
  1093 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:bn-IN
  1069 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:eu-ES
  1059 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:be-BY
  5146 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:bs-Latn-BA
  1026 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:bg-BG
  1027 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ca-ES
  1170 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ku-Arab-IQ
  1116 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:chr-Cher-US
  2052 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:zh-CN
  1028 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:zh-TW
  1050 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:hr-HR
  1029 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:cs-CZ
  1030 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:da-DK
  1164 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:prs-AF
  1043 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:nl-NL
  1033 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:en-US
  1061 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:et-EE
  1124 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:fil-PH
  1035 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:fi-FI
  1036 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:fr-FR
  1110 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:gl-ES
  1079 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ka-GE
  1031 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:de-DE
  1032 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:el-GR
  1095 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:gu-IN
  1128 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ha-Latn-NG
  1037 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:he-IL
  1081 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:hi-IN
  1038 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:hu-HU
  1039 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:is-IS
  1136 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ig-NG
  1057 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:id-ID
  2141 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:iu-Latn-CA
  2108 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ga-IE
  1076 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:xh-ZA
  1077 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:zu-ZA
  1040 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:it-IT
  1041 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ja-JP
  1099 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:kn-IN
  1087 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:kk-KZ
  1107 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:km-KH
  1158 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:quc-Latn-GT
  1159 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:rw-RW
  1089 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sw-KE
  1111 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:kok-IN
  1042 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ko-KR
  1088 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ky-KG
  1062 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:lv-LV
  1063 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:lt-LT
  1134 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:lb-LU
  1086 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ms-MY
  1100 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ml-IN
  1082 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:mt-MT
  1153 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:mi-NZ
  1102 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:mr-IN
  1104 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:mn-MN
  1071 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:mk-MK
  1121 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ne-NP
  1044 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:nb-NO
  2068 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:nn-NO
  1096 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:or-IN
  1065 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:fa-IR
  1045 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:pl-PL
  1046 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:pt-BR
  2070 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:pt-PT
  1094 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:pa-IN
  2118 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:pa-Arab-PK
  3179 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:quz-PE
  1048 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ro-RO
  1049 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ru-RU
  1169 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:gd-GB
  3098 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sr-Cyrl-CS
  7194 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sr-Cyrl-BA
  2074 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sr-Latn-CS
  1132 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:nso-ZA
  1074 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:tn-ZA
  2137 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sd-Arab-PK
  1115 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:si-LK
  1051 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sk-SK
  1060 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sl-SI
  3082 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:es-ES
  1053 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:sv-SE
  1064 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:tg-Cyrl-TJ
  1097 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ta-IN
  1092 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:tt-RU
  1098 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:te-IN
  1054 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:th-TH
  1139 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ti-ET
  1055 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:tr-TR
  1090 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:tk-TM
  1058 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:uk-UA
  1056 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ur-PK
  1152 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ug-CN
  1091 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:uz-Latn-UZ
  2051 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:ca-ES-valencia
  1066 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:vi-VN
  1106 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:cy-GB
  1160 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:wo-SN
  1130 | software\policies\microsoft\office\16.0\common\languageresources | helplanguagetag | s:yo-NG
TurnOffComingSoon = Switch
  Enable | software\policies\microsoft\office\16.0\common\general | disablecomingsoon | d:1
  Disable | software\policies\microsoft\office\16.0\common\general | disablecomingsoon | d:0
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
