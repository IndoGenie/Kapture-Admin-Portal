# Kapture Admin Portal v0.6.8.4

## Protected metadata and upload correction
- Corrected the prior v0.6.8.3 use of `Files/AddUsingPath` as a REST file endpoint. REST file creation now uses `Files/AddStubUsingPath` followed by a `$value` PUT, with the documented classic `Files/add` fallback.
- Folder resolution now checks both ResourcePath and classic server-relative endpoints.
- Folder creation now tries the documented REST `Folders/AddUsingPath(decodedurl=...)` endpoint before the classic parent-folder `Folders/add` fallback.
- Added explicit response-body diagnostics for folder creation and resolution failures.
- The direct SharePoint import and computer-upload flows continue to fail closed: a restricted document is not counted as successful unless its sidecar metadata and item permissions are applied. Failed restricted uploads are removed where SharePoint permits cleanup.
- All three package version declarations and the deterministic GitHub Actions workflow are updated to 0.6.8.4.

## Validation status
Static source and version validation only. Live SharePoint folder creation, protected sidecar creation, ACL verification, SPFx compilation and tenant deployment remain unverified until run in the Indovance tenant.
