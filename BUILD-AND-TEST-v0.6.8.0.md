# Build and tenant acceptance — v0.6.8.0

## Build environment
Use Node.js 18.19.0 (SPFx 1.20 project engine).

```bash
npm install --no-audit --no-fund
npx gulp clean
npx gulp bundle --ship
npx gulp package-solution --ship
```

Expected package: `sharepoint/solution/kapture-admin-portal.sppkg`.

## Deployment
1. Commit `Kapture-Admin-Portal-SPFx-Source-v0.6.8.0-SharePoint-Bulk-Import-Security-Fix.zip` to the Kapture Admin Portal repository on `main`.
2. Replace `.github/workflows/build.yml` with `build-kapture-admin-portal-v0.6.8.0.yml`.
3. Run **Build Kapture Admin Portal SPFx Package** and confirm the job succeeds and uploads `kapture-admin-portal-sppkg-v0.6.8.0`.
4. Deploy the generated SPPKG to the tenant App Catalog and update the Kapture Admin Portal app on the Kapture site.
5. Confirm the deployed package version is 0.6.8.0 before testing imports.

## Tenant acceptance test
1. Import one Company-wide test document from Mechanical and verify destination copy, metadata and index entry.
2. Import one Restricted test document with `virendra.upadhyay@indovance.com` as the authorised email. Verify the sidecar file and document each have unique permissions, and that the authorised account can open the document while an unauthorised account cannot.
3. Test Leadership Only with a non-sensitive test document and verify only Kapture Super Admins and Kapture Leadership can access it.
4. Test one Company-wide document from each remaining department: Finance, HR, Marketing, Sales, Training and Development, IT, BES, AI, Technology and Operations. For Operations, test at least one sub-department.
5. Test a multi-folder selection with the Excel manifest. Reconcile selected count = imported + duplicate-skipped + failed. No item may be reported imported unless its destination copy and required metadata are verified.
6. Confirm duplicate destination files are skipped without overwrite and source files remain unchanged.
7. Confirm the SharePoint import dialog's Import button remains visible at 100% browser zoom and the list scrolls independently.

## Verification status
Source-level correction is included. Build and tenant-level SharePoint permission tests must pass before treating this release as production-validated. A generated source archive is not evidence that the tenant has been updated.
