# Build and tenant acceptance — v0.6.8.2

Build with Node.js 18.19.0 using `.github/workflows/build.yml` or run:

```bash
npm install --no-audit --no-fund
npx gulp clean
npx gulp bundle --ship
npx gulp package-solution --ship
```

Expected package: `sharepoint/solution/kapture-admin-portal.sppkg`.

Tenant acceptance:
1. Deploy the generated v0.6.8.2 SPPKG through the tenant App Catalog and update the Kapture site app.
2. Open Admin Portal and refresh the browser to load the new web-part bundle.
3. Import one Company-wide test document. Confirm it appears in the repository.
4. Import one Restricted Work Order Form with a test authorised employee. Confirm the document and its JSON sidecar are created and each has unique permissions.
5. Test access with an authorised and an unauthorised employee account.
6. Only after those checks pass, bulk-import the remaining Mechanical files and repeat for Finance, HR, Marketing, Sales, Training and Development, and other departments.

The importer validates confidential metadata before copying any files. Do not use batch-wide Restricted settings for mixed public/reference and Work Order Form content; use the per-file Excel manifest.
