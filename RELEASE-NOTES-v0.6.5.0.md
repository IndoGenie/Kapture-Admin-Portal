# Kapture Admin Portal v0.6.5.0 — Direct SharePoint import

## Included
- Added **Import directly from SharePoint** to the Admin Portal document intake workspace.
- Lists document libraries available to the signed-in user on the current Kapture site.
- Provides folder navigation and file selection without downloading source documents to the administrator's computer.
- Supports selecting individual files, multiple files, or all files recursively within the current folder and its subfolders.
- Copies selected files server-to-server into the configured Kapture Knowledge Repository destination using the signed-in user's delegated SharePoint permissions.
- Uses the existing department/category destination structure and `_KaptureIndex.json` metadata workflow.
- Skips files whose destination names already exist; does not overwrite existing repository files.
- Reuses the existing confidentiality sidecar and document-permission workflow for Restricted and Leadership Only imports.
- Aligns the SPFx web-part manifest version with the solution package version (0.6.5.0).

## Important behaviour and safeguards
- The administrator must have read access to the source documents and create/copy permissions in the destination repository.
- Every selected batch is assigned the Department, Operations sub-department (if applicable), Category, Description, Tags, Must-read and Confidentiality settings currently selected in the Admin Portal. Review these values before importing.
- **Copied files inherit the destination folder permissions.** The import UI warns administrators to review confidentiality and authorised users before copying. Source item-level permissions are not represented as an automatic permission-preserving migration. Do not import restricted material as Company-wide.
- Files are copied; source documents are not moved or deleted.
- The feature is scoped to document libraries in the current SharePoint web/site. It does not crawl other SharePoint sites or OneDrive.
- Duplicate detection is destination-path/name based. Existing files are skipped and never overwritten.

## Validation status
- TypeScript/TSX transpilation syntax check: passed.
- Full SPFx production bundle/package: not run in this environment. Dependency installation did not complete, and the available local Node.js runtime is v22.16.0 while this project specifies Node.js 18.x.
- Live SharePoint folder browsing, delegated copy permissions, confidentiality ACLs, and employee Wiki visibility must be validated in the Kapture tenant after the package is built and deployed.

## Build
Use Node.js 18.19.0 in the existing GitHub Actions workflow. Upload the updated source ZIP to the repository root and run the existing **Build Kapture Admin Portal SPFx Package** workflow. Deploy only the generated `sharepoint/solution/kapture-admin-portal.sppkg` after a successful build and tenant smoke test.
