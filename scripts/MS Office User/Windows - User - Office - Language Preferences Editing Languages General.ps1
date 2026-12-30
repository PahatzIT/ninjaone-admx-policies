<#
.SYNOPSIS
    Configures Office policies (user): Language Preferences Editing Languages General.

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

.PARAMETER PrimaryEditingLanguage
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
    .\Configure-Policy.ps1 -PrimaryEditingLanguage "Not Configured"
    Removes the policy of the field PrimaryEditingLanguage.
#>

[CmdletBinding()]
param (
    [string]$PrimaryEditingLanguage
)

$ErrorActionPreference = 'Stop'

$App = 'Office'
$Topic = 'Language Preferences Editing Languages General'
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
PrimaryEditingLanguage = Choice
  Value | software\policies\microsoft\office\16.0\common\languageresources | installlanguage | DWord
  1078 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:af-ZA
  1052 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sq-AL
  1156 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:gsw-FR
  1118 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:am-ET
  5121 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-DZ
  15361 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-BH
  3073 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-EG
  2049 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-IQ
  11265 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-JO
  13313 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-KW
  12289 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-LB
  4097 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-LY
  6145 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-MA
  8193 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-OM
  16385 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-QA
  1025 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-SA
  10241 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-SY
  7169 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-TN
  14337 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-AE
  9217 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ar-YE
  1067 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:hy-AM
  1101 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:as-IN
  2092 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:az-Cyrl-AZ
  1068 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:az-Latn-AZ
  2117 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:bn-BD
  1093 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:bn-IN
  1133 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ba-RU
  1069 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:eu-ES
  1059 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:be-BY
  8218 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:bs-Cyrl-BA
  5146 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:bs-Latn-BA
  1150 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:br-FR
  1026 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:bg-BG
  1109 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:my-MM
  1027 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ca-ES
  1170 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ku-Arab-IQ
  1116 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:chr-Cher-US
  2052 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:zh-CN
  3076 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:zh-HK
  5124 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:zh-MO
  4100 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:zh-SG
  1028 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:zh-TW
  1155 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:co-FR
  4122 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:hr-BA
  1050 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:hr-HR
  1029 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:cs-CZ
  1030 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:da-DK
  1164 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:prs-AF
  1125 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:dv-MV
  2067 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:nl-BE
  1043 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:nl-NL
  1126 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:bin-NG
  3081 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-AU
  10249 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-BZ
  4105 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-CA
  9225 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-029
  15369 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-HK
  16393 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-IN
  14345 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-ID
  6153 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-IE
  8201 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-JM
  17417 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-MY
  5129 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-NZ
  13321 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-PH
  18441 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-SG
  7177 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-ZA
  11273 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-TT
  2057 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-GB
  1033 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-US
  12297 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:en-ZW
  1061 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:et-EE
  1080 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fo-FO
  1124 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fil-PH
  1035 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fi-FI
  2060 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-BE
  11276 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-CM
  3084 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-CA
  7180 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-029
  9228 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-CD
  12300 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-CI
  1036 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-FR
  15372 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-HT
  5132 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-LU
  13324 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-ML
  6156 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-MC
  14348 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-MA
  8204 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-RE
  10252 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-SN
  4108 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fr-CH
  1122 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fy-NL
  1127 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ff-NG
  1169 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:gd-GB
  1110 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:gl-ES
  1079 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ka-GE
  3079 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:de-AT
  1031 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:de-DE
  5127 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:de-LI
  4103 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:de-LU
  2055 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:de-CH
  1032 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:el-GR
  1135 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:kl-GL
  1140 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:gn-PY
  1095 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:gu-IN
  1128 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ha-Latn-NG
  1141 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:haw-US
  1037 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:he-IL
  1081 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:hi-IN
  1038 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:hu-HU
  1129 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ibb-NG
  1039 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:is-IS
  1136 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ig-NG
  1057 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:id-ID
  2141 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:iu-Latn-CA
  1117 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:iu-Cans-CA
  2108 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ga-IE
  1077 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:zu-ZA
  1076 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:xh-ZA
  1040 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:it-IT
  2064 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:it-CH
  1041 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ja-JP
  1099 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:kn-IN
  1137 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:kr-NG
  1120 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ks-Arab-IN
  2144 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ks-Deva-IN
  1087 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:kk-KZ
  1107 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:km-KH
  1158 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:quc-Latn-GT
  1159 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:rw-RW
  1111 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:kok-IN
  1042 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ko-KR
  1088 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ky-KG
  1108 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:lo-LA
  1142 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:la-Latn
  1062 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:lv-LV
  1063 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:lt-LT
  1134 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:lb-LU
  1071 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:mk-MK
  2110 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ms-BN
  1086 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ms-MY
  1100 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ml-IN
  1082 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:mt-MT
  1112 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:mni-IN
  1153 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:mi-NZ
  1146 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:arn-CL
  1102 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:mr-IN
  1148 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:moh-CA
  1104 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:mn-MN
  2128 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:mn-Mong-CN
  2145 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ne-IN
  1121 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ne-NP
  1044 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:nb-NO
  2068 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:nn-NO
  1154 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:oc-FR
  1138 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:om-ET
  1096 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:or-IN
  1145 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:pap-029
  1123 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ps-AF
  1065 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:fa-IR
  1045 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:pl-PL
  1046 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:pt-BR
  2070 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:pt-PT
  1094 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:pa-IN
  2118 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:pa-Arab-PK
  1131 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:quz-BO
  2155 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:quz-EC
  3179 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:quz-PE
  1047 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:rm-CH
  2072 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ro-MD
  1048 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ro-RO
  2073 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ru-MD
  1049 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ru-RU
  9275 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:smn-FI
  4155 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:smj-NO
  5179 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:smj-SE
  3131 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:se-FI
  1083 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:se-NO
  2107 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:se-SE
  8251 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sms-FI
  6203 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sma-NO
  7227 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sma-SE
  1103 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sa-IN
  7194 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sr-Cyrl-BA
  6170 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sr-Latn-BA
  3098 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sr-Cyrl-CS
  10266 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sr-Cyrl-RS
  12314 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sr-Cyrl-ME
  2074 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sr-Latn-CS
  11290 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sr-Latn-ME
  9242 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sr-Latn-RS
  1072 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:st-ZA
  1132 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:nso-ZA
  1074 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:tn-ZA
  1113 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sd-Deva-IN
  2137 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sd-Arab-PK
  1115 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:si-LK
  1051 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sk-SK
  1060 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sl-SI
  1143 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:so-SO
  2094 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:dsb-DE
  1070 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:hsb-DE
  11274 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-AR
  16394 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-BO
  13322 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-CL
  9226 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-CO
  5130 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-CR
  7178 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-DO
  12298 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-EC
  17418 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-SV
  4106 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-GT
  18442 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-HN
  2058 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-MX
  19466 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-NI
  6154 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-PA
  15370 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-PY
  10250 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-PE
  20490 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-PR
  3082 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-ES
  21514 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-US
  14346 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-UY
  8202 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:es-VE
  1089 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sw-KE
  2077 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sv-FI
  1053 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sv-SE
  1114 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:syr-SY
  2143 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:tzm-Latn-DZ
  1119 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:tzm-Arab-MA
  1097 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ta-IN
  1092 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:tt-RU
  1098 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:te-IN
  1064 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:tg-Cyrl-TJ
  1054 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:th-TH
  1105 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:bo-CN
  2163 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ti-ER
  1139 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ti-ET
  1055 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:tr-TR
  1090 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:tk-TM
  1152 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ug-CN
  1058 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:uk-UA
  1056 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ur-PK
  2115 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:uz-Cyrl-UZ
  1091 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:uz-Latn-UZ
  2051 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ca-ES-valencia
  1075 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ve-ZA
  1066 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:vi-VN
  1106 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:cy-GB
  1160 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:wo-SN
  1073 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ts-ZA
  1157 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:sah-RU
  1144 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:ii-CN
  1085 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:yi-Hebr
  1130 | software\policies\microsoft\office\16.0\common\languageresources | preferrededitinglanguage | s:yo-NG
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
