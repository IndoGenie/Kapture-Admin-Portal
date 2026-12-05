# Kapture Admin Portal v0.6.2.8 — People Picker Directory Search Fix

- Added a second directory lookup using Microsoft 365 Substrate search when the default SharePoint People Picker query returns no matches.
- Expanded parsing for SharePoint People Picker response wrappers and account-name/email variants.
- Search errors are now surfaced in the dialog instead of being silently converted into “No matching people found”.
- Kept the existing manual email fallback and document-permission workflow.

## Validation

- TypeScript source updated and package/solution/manifest versions aligned to 0.6.2.8.
- Full SPFx production compilation and live tenant directory lookup still require the project's Node 18.19.0 build environment and Kapture tenant.
