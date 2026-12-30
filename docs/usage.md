# Using the scripts

## Values

| Entry | Effect |
|---|---|
| empty | The setting is not touched |
| `Enable` / `Disable` | Sets the policy |
| An option such as `2 - Force Deny` | Sets this value |
| Text or number | Sets this value |
| `Not Configured` | Removes the policy, the default of Windows or the app applies again |

- **Lists:** separate entries with a comma. A list replaces the existing list, unless the field says that entries are added.
- **Pairs:** some lists need `name=value`, for example the Site to Zone Assignment List: `https://intranet.example=1`.
- **Characters:** NinjaOne does not allow some characters in text fields. Write them as `{amp}` `{pipe}` `{semicolon}` `{dollar}` `{lt}` `{gt}` `{excl}`. Many scripts also know `{backtick}` and `{comma}`, see the description of the script.

## Names

- `Windows - Computer - Notepad`: Windows setting for the computer
- `Windows - User - Outlook - Meeting Workspace`: Outlook setting for all users of the device
- `Recommended`: sets a default that the user can change

If a policy exists for computer and user, only the computer version is included.

## User policies

These scripts run as System and load the registry of every profile. They also write to the default profile, so new users get the settings. Run them again on a schedule or at sign-in if you want to restore changed values. Values that already match stay untouched.

## Undo

1. Run the same script with `Not Configured` for the field.
2. For the exact old value, see the CSV file in the log folder.

`Not Configured` removes the value, it does not restore an older one.

## First test

1. Choose a test device and one harmless script, for example `Windows - Computer - Notepad`.
2. Set one field, run the script as System and read the output.
3. Check the value in the registry and the effect in the app.
4. Run it again with `Not Configured` and check that the value is gone.
5. Repeat this with a `User` script and with a script that has a list.
