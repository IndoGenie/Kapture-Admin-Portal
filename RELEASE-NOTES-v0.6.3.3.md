# Kapture Admin Portal v0.6.3.3

- Added `Work Order Form` as a supported document category.
- Bulk manifest import now supports Excel (`.xlsx`/`.xls`) and CSV files.
- Added `Confidential`, `AuthorizedGroups`, and `AuthorizedEmails` manifest fields.
- Confidential uploads are restricted to Kapture Super Admins and require at least one explicit authorised group or email.
- Confidential files receive document-level SharePoint permissions and protected metadata; confidential metadata is excluded from the shared index.
- If a confidential upload cannot be secured, the app attempts to remove the uploaded file and reports a security warning if cleanup fails.

Build and tenant permission tests remain to be completed.
