# Build and tenant acceptance — v0.6.7.0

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
1. Commit the complete v0.6.7.0 source ZIP to the Kapture Admin Portal repository on `main`.
2. Replace the repository workflow at `.github/workflows/build.yml` with the supplied v0.6.7.0 workflow.
3. Run **Build Kapture Admin Portal SPFx Package** and confirm the job succeeds and uploads `kapture-admin-portal-sppkg-v0.6.7.0`.
4. Deploy the generated SPPKG to the tenant App Catalog and update the Kapture Admin Portal app on the Kapture site.
5. Confirm the deployed web-part version is 0.6.7.0 before testing imports.

## Tenant acceptance test
1. Use a small test batch first: one file from `Mechanical drawing`, one from `Drawing checking`, one from `Sheet Metal`, and one from `WOF_Mechanical`.
2. Load the existing 62-row Mechanical manifest. Its absolute `SourcePath` entries must match the corresponding SharePoint server-relative paths.
3. Confirm all four rows match; confirm the importer creates destination folders and the protected metadata folder before copying confidential files.
4. Confirm each destination file exists and is readable in the Kapture repository; verify the `_KaptureIndex.json` entry for Company-wide files and protected sidecar/ACL for Restricted or Leadership Only files.
5. Confirm source files remain in their original folders and destination collisions are skipped without overwrite.
6. Only after the four-file test passes, select the full Mechanical folder and import the remaining files.
7. Reconcile selected count = imported + skipped-existing + failed. Every failed item must retain a specific SharePoint response detail; no item may be reported as imported unless the destination file and its required metadata are verified.
8. Test Restricted access with an authorised and unauthorised employee account before using the importer for production confidential material.

## Verification status
- Source patch reviewed for the absolute SourcePath matching defect, SharePoint folder creation defect, and file-copy fallback.
- TypeScript transpilation and manifest matching checks must pass in CI.
- Full SPFx production build and live tenant acceptance remain pending until the GitHub Actions workflow is run and the SPPKG is deployed. A successful source ZIP creation is not evidence of tenant deployment or successful live import.
