# Kapture Admin Portal v0.6.2.7 – People Picker Lookup Fix

## Fix
- Corrected the SharePoint Client People Picker request payload. `queryParams` is now sent as a JSON object rather than a JSON-encoded string nested inside the request body.
- Added explicit supported query flags and retained user-only results with `PrincipalType: 1`.
- Hardened parsing for SharePoint response wrappers that return results under `value`, `results`, or `d.ClientPeoplePickerSearchUser`.

## Expected behaviour
- Typing an employee name or email address should return matching directory suggestions when the account is discoverable by the SharePoint People Picker for this site.
- Selecting a suggestion adds the resolved person to the authorised employee list.
- The existing manual email fallback and SharePoint `ensureuser` validation during permission application remain available.

## Validation
- Confirmed the request payload no longer double-serializes `queryParams`.
- Confirmed package and solution versions are both 0.6.2.7.
- ZIP integrity and JSON syntax checks performed.
- Full SPFx production compilation was not run in this environment.
