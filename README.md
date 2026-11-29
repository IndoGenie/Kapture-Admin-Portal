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
