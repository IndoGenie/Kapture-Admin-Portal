# Build and tenant acceptance — v0.6.6.0

## Build environment
Use Node.js 18.19.0 (SPFx 1.20 project engine).

```bash
npm install --no-audit --no-fund
npx gulp clean
npx gulp bundle --ship
npx gulp package-solution --ship
```

Expected App Catalog package: `sharepoint/solution/kapture-admin-portal.sppkg`.

## Functional acceptance
1. Deploy the package to a test site/App Catalog and open Kapture Admin Portal as a Kapture Super Admin.
2. Open Direct SharePoint Import and download the Excel manifest template.
3. Populate a test manifest with at least two files in different folders and different metadata. Include a Company-wide row and a Restricted row with an authorised employee email.
4. Upload the manifest in the SharePoint import dialog; confirm the row count appears.
5. Browse the source library and select the exact files.
6. Import. Confirm each file is copied to its own department/sub-department/category destination and receives its own title, description, tags, Must-read and confidentiality metadata.
7. Confirm a missing manifest row or invalid metadata stops the entire batch before any file is copied.
8. Test duplicate filenames in different folders using SourcePath. Confirm each selected file matches its intended manifest row.
9. Test a duplicate destination filename. Confirm it is skipped and never overwritten.
10. Test Restricted access using separate authorised and unauthorised employee accounts. Confirm both the document and protected metadata sidecar are permission-trimmed.
11. Test Leadership Only access and confirm the `Kapture Leadership` and `Kapture Super Admins` groups exist and have the intended access.
12. Confirm source documents remain unchanged and the Employee Wiki displays the imported files with the expected metadata.
13. Confirm the existing computer-based bulk uploader still accepts the same manifest.

## Verification status
- TypeScript/TSX transpilation syntax check: passed for all 4 non-declaration TypeScript/TSX source files using TypeScript 5.8.3 (zero diagnostics).
- Package version alignment: passed (`package.json`, `config/package-solution.json`, and the SPFx web-part manifest all set to `0.6.6.0`).
- Source ZIP integrity: passed (`unzip -t`, no archive errors).
- Full SPFx production bundle and `.sppkg`: requires Node.js 18.19.0 and dependency installation. The available local runtime is Node.js 22.16.0, outside the project's declared Node 18.x engine.
- Live SharePoint tenant acceptance: pending deployment and tests above.
