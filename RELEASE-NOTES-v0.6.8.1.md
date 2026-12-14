# Kapture Admin Portal — v0.6.8.1

## Protected metadata creation compatibility fix

- Fixes the failing SharePoint confidential metadata sidecar creation path.
- Uses SharePoint ResourcePath `GetFolderByServerRelativePath(...)/Files/AddUsingPath(...)` as the primary file-creation API.
- Falls back to the classic `GetFolderByServerRelativeUrl(...)/Files/add(...)` endpoint for older SharePoint REST implementations.
- Verifies the created sidecar exists before applying its item-level permissions and reporting an import as successful.
- Returns both endpoint statuses and SharePoint response details if both creation methods fail, rather than a generic 404.
- Preserves fail-closed behaviour: confidential source copies are removed if the metadata sidecar or required permissions cannot be established.
- Applies to all departments and Operations sub-departments using the same SharePoint importer.

## Validation still required

Build the SPFx package, deploy it, then test one Company-wide file and one Restricted file with `virendra.upadhyay@indovance.com`. Confirm the sidecar and document each have unique permissions before bulk importing the remaining Mechanical files.
