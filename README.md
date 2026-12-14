# Kapture Admin Portal SPFx — v0.6.6.0

Current release: v0.6.8.2 — SharePoint confidential metadata REST creation correction. See RELEASE-NOTES-v0.6.8.2.md and BUILD-AND-TEST-v0.6.8.2.md. See `RELEASE-NOTES-v0.6.6.0.md` and `BUILD-AND-TEST-v0.6.6.0.md` for the new workflow and acceptance tests. Historical release notes below are retained for traceability.

# Kapture Admin Portal SPFx — v0.5.0.0

Super Admin platform-settings release based on v0.4.4.0. Existing SharePoint solution ID, web-part ID, repository folder and `_KaptureIndex.json` upload workflow are preserved.

## New in v0.4.5.0
- Adds a Platform Settings workspace visible only to SharePoint Site Collection Administrators or members of the SharePoint group named `Kapture Super Admins`.
- Settings include primary/accent colours, optional logo HTTPS URL, Employee Wiki hero title/description, and visibility toggles for curated knowledge collections, latest knowledge and Learning on Demand.
- Includes an in-portal preview and publish action.
- Persists settings in `_KaptureConfig.json` at the root of the existing Kapture Knowledge Repository.
- Admin portal applies the configured brand colours to its own interface; Employee Wiki reads the same configuration file.
- Settings writes use the signed-in SharePoint user's identity. No service account or app-only access is introduced.

## Permissions and setup
- The signed-in Super Admin must have permission to create `_KaptureConfig.json` in the repository root and edit it on subsequent saves.
- Employees need read access to `_KaptureConfig.json` and the documents they are allowed to view.
- For delegated Super Admin access, create/use a SharePoint group titled exactly `Kapture Super Admins` and add approved administrators. Site Collection Administrators are also recognised.
- This is UI-level role gating plus SharePoint permissions. Keep write permissions limited to trusted administrators; do not rely on hiding the Settings button as the only security boundary.

## Build
Use the existing GitHub Actions workflow and Node.js 18.19.0. The source ZIP is not an App Catalog package. Only deploy the generated `sharepoint/solution/kapture-admin-portal.sppkg` after GitHub Actions succeeds.

```bash
npm install --no-audit --no-fund
npx gulp clean
npx gulp bundle --ship
npx gulp package-solution --ship
```

## v0.4.6.0 update
- Renamed the Workspace navigation to Document workspace to clarify its purpose.
- Added clickable document names; filename and Preview open the same in-portal preview panel.
- Replaced the SharePoint `?web=1` dialog launch with an embedded PDF/file view and the SharePoint Office `Doc.aspx?action=embedview` experience for Word, Excel and PowerPoint files.
- Added font-family and hero-alignment settings to the shared portal configuration.
- Added group-based Department Admin recognition using `Kapture Admins - <Department>` group names, restricted department choices and upload metadata validation, and scoped repository browsing to assigned departments.
- Retained the existing `_KaptureIndex.json` metadata workflow and `_KaptureConfig.json` settings store.

Note: department-level security must also be enforced through SharePoint folder permissions. Client-side role checks are not a substitute for SharePoint permissions. A full SPFx production build must be run by GitHub Actions; local dependency installation was unavailable in this environment.


## v0.4.6.1 correction
- Repository browsing no longer filters department folders based on application group membership. Users see the documents SharePoint permissions allow them to read; SharePoint folder permissions remain the security boundary.
- Department upload eligibility remains restricted to Super Admins and recognised Department Admin groups.
- Department coverage analytics now calculate from all repository documents visible to the signed-in user.
- Removed the redundant Document workspace navigation button because the document workspace is already the default screen. Platform Settings remains available only to recognised Super Admins.
- Normalised SharePoint group title matching for Super Admin and Department Admin recognition.


## v0.4.6.2 changes

In-portal PDF reader: removed the separate Preview action; selecting a document opens a full-viewport Kapture reader. PDFs are rendered page-for-page with PDF.js. Existing repository, index, configuration and role checks retained.

## v0.4.7.0 — Knowledge article reader
The Admin Portal PDF reader now uses the same text-first article approach as the Employee Wiki: structured source text plus cropped visual assets for image-led pages, rendered inside the portal. The original SharePoint PDF remains unchanged.


## v0.4.8.0 — Feedback & content insights
- Adds a Super Admin-only Feedback insights workspace.
- Reads employee feedback from the SharePoint `KaptureWikiFeedback` list.
- Shows total ratings, positive and improvement responses, positive-rating percentage, distinct articles rated, article-level breakdown, monthly response trend and recent feedback comments.
- Does not claim to measure page views, unique visitors, search activity or reading completion; those events are not currently instrumented.
- If the feedback list is missing or permissions are insufficient, the dashboard displays an explicit setup/access message.
- Existing solution ID, web-part ID, repository folder, `_KaptureIndex.json` and `_KaptureConfig.json` workflows are retained.

### Feedback list dependency
Use the existing `KaptureWikiFeedback` SharePoint list on the existing Kapture site before using the dashboard. Required columns: `Title` (default), `ArticlePath` (single line), `ArticleTitle` (single line), `Vote` (single line; `yes` or `no`), `Comments` (multiple lines), `UserEmail` (single line), `Department` (single line), and `Category` (single line). Employees need Add Items permission; authorised Super Admins need read access to all items. Configure item-level permissions so employees cannot read other employees’ feedback. See `SHAREPOINT-DATA-SETUP-v0.4.8.0.md`.


## v0.5.0.0 — Consolidated Admin Portal update
- Adds custom upload tags; values are saved in `_KaptureIndex.json` and rediscovered from indexed document metadata for later uploads.
- Makes repository document cards a single click target.
- Adds collection and synonym management to Super Admin Platform Settings, using `_KaptureConfig.json` fields supported by the Employee Wiki.
- Adds Back to Workspace navigation to Feedback Insights.
- Adds 10-row pagination to article-level and recent employee feedback, with search and department/vote filters.
- Reads `KaptureWikiFeedback` through SharePoint OData paging.
- See `RELEASE-NOTES-v0.5.0.0.md`, `SHAREPOINT-DATA-SETUP-v0.5.0.0.md` and `TENANT-ACCEPTANCE-v0.5.0.0.md`.

## Build and package v0.5.0.0
Use Node.js 18.19.0 with the existing GitHub Actions workflow. This source archive is not an App Catalog package.

```bash
npm install --no-audit --no-fund
npx gulp clean
npx gulp bundle --ship
npx gulp package-solution --ship
```

Only deploy `sharepoint/solution/kapture-admin-portal.sppkg` after the workflow and tenant acceptance checklist pass.


## v0.6.5.0 — Direct SharePoint import
- Use **Import directly from SharePoint** in the upload workspace to browse document libraries on the current Kapture site.
- Select individual files or recursively select all files in a folder and its subfolders.
- Import copies files server-to-server into the configured Kapture Knowledge Repository; administrators do not download and re-upload files.
- The selected batch uses the destination Department, Category and confidentiality metadata in the upload form. Duplicate destination filenames are skipped without overwriting.
- Review confidentiality carefully: copied files inherit destination folder permissions. The importer does not automatically preserve unique source item permissions.
- See `RELEASE-NOTES-v0.6.5.0.md` for scope and validation limitations.


## v0.6.8.3 consolidated release
See `RELEASE-NOTES-v0.6.8.3.md` and `BUILD-AND-TEST-v0.6.8.3.md`. The build workflow requires the exact v0.6.8.3 source archive and has no legacy-source fallback.
