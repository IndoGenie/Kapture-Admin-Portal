# Kapture Admin Portal v0.6.6.0 — SharePoint manifest-based bulk import

## Added
- SharePoint Direct Import now accepts the same Excel/CSV metadata manifest used by the computer-based bulk uploader.
- Each selected SharePoint source file is matched to its own manifest row and receives its own Department, Operations SubDepartment, Category, Description, Tags, DisplayTitle, MustRead and confidentiality settings.
- Added `SourcePath` to support duplicate filenames in different source folders. It can be a site-relative folder suffix (for example `Kapture wiki/Mechanical`) or a server-relative path.
- Added an actual `.xlsx` manifest template download with sample Company-wide and Restricted rows.
- Added whole-batch preflight validation. If any selected file has missing/ambiguous metadata, invalid destination metadata, unauthorised department assignment, invalid email, or an unsupported confidentiality configuration, the batch is stopped before any document is copied.
- Per-file destination folders are created in the configured Kapture Knowledge Repository. Existing destination files are skipped without overwrite.
- Restricted and Leadership Only files reuse the existing protected metadata sidecar and SharePoint item-permission workflow. Failed confidential copies are removed on a best-effort basis rather than left with inherited access.
- Company-wide metadata is added to `_KaptureIndex.json`; source documents are never modified or deleted.
- Existing common-metadata SharePoint import remains available when no manifest is loaded. Existing computer-based bulk upload continues to accept the manifest.

## Manifest columns
`FileName` (required), `Department` (required), `Category` (required), `SourcePath` (recommended when filenames repeat), `DisplayTitle`, `SubDepartment`, `Description`, `Tags`, `MustRead`, `ConfidentialityLevel`, `AuthorizedEmails`.

`ConfidentialityLevel` accepts `Company-wide`, `Restricted`, or `Leadership Only`. Restricted rows require one or more semicolon-separated `AuthorizedEmails` values. `SourcePath` is matched as a suffix against the selected SharePoint file's server-relative path.

## Security and operational notes
- SharePoint server-side copy does not preserve source item-level unique permissions. The destination receives destination-folder inheritance first; the existing Kapture confidentiality workflow then applies destination item permissions for Restricted and Leadership Only documents.
- Validate the destination audience and source confidentiality before importing. Test with separate authorised and unauthorised employee accounts.
- The source file remains in its original SharePoint location. Destination filename collisions are skipped; no overwrite is performed.
- A successful source-code build does not prove live tenant permissions, library browsing, copy operations, employee Wiki visibility or confidentiality ACLs. Those require tenant smoke tests after deployment.
