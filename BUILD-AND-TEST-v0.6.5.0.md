# Build and tenant test — v0.6.5.0

## Build environment
- Node.js: 18.19.0 (project engine requires Node 18.x)
- npm: compatible npm bundled with Node 18

## Production build
```bash
npm install --no-audit --no-fund
npx gulp clean
npx gulp bundle --ship
npx gulp package-solution --ship
```

Expected package: `sharepoint/solution/kapture-admin-portal.sppkg`.

The included GitHub Actions workflow already installs Node.js 18.19.0 and builds the newest `Kapture-Admin-Portal-SPFx-Source*.zip` uploaded to the repository root.

## Tenant smoke test
1. Deploy the generated package to the tenant App Catalog and update the existing Kapture Admin Portal app.
2. Open the Admin Portal using a Kapture Super Admin account.
3. Confirm the configured repository folder loads and the existing upload, document preview, metadata, confidentiality and settings workflows still work.
4. Choose a destination Department and Category in the upload form.
5. Select **Import directly from SharePoint**.
6. Confirm document libraries available to the current user are listed; browse `Documents` → `Kapture wiki` → a department folder.
7. Select one test file and import it. Confirm the source remains unchanged and a copy appears under the configured Kapture Knowledge Repository destination.
8. Select multiple test files, then test **Select all files in this folder + subfolders**. Confirm progress, imported count and duplicate skipping.
9. Re-import the same file and confirm it is skipped, not overwritten.
10. Test with a Department Admin who has access to the relevant source and destination folders. Confirm out-of-department imports are blocked by the application and SharePoint permissions.
11. Test Restricted import with a test document and approved test employee. Verify direct access and employee Wiki visibility with both authorised and unauthorised accounts before production use.

## Security note
A SharePoint server-side copy creates a destination file that inherits destination folder permissions. The source item's unique permissions are not automatically carried over as a permission-preserving migration. Never import sensitive source files as Company-wide unless that matches the intended audience. Use Restricted / Leadership Only with validated ACLs, or first configure the destination folder's SharePoint permissions appropriately.

## Current verification
- TypeScript/TSX syntax transpilation: passed using TypeScript 5.8.3.
- Package version alignment: `package.json`, `config/package-solution.json`, and web-part manifest all set to `0.6.5.0`.
- Production SPFx bundle/package: pending. Dependency installation did not complete in the available environment; local Node.js is 22.16.0, outside this project's declared Node 18.x engine.
- Live SharePoint tenant tests: pending deployment.
