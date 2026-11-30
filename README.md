# Kapture Admin Portal SPFx — v0.4.5.0

Super Admin platform-settings release based on v0.4.4.0. Existing SharePoint solution ID, web-part ID, repository folder and `_KaptureIndex.json` upload workflow are preserved.

## New in v0.4.5.0
- Adds a Platform Settings workspace visible only to SharePoint Site Collection Administrators or members of the SharePoint group named `Kapture Super Admins`.
- Settings include primary/accent colours, optional logo HTTPS URL, Employee Wiki hero title/description, and visibility toggles for topic discovery, latest knowledge and Learning on Demand.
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
