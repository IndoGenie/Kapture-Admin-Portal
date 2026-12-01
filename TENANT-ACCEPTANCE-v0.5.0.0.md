# Kapture Admin Portal v0.5.0.0 — Tenant acceptance checklist

## Build and deployment gate
- [ ] GitHub Actions completes using Node 18.19.0.
- [ ] SPFx bundle completes without errors.
- [ ] `.sppkg` is generated and non-empty.
- [ ] Existing solution ID and web-part ID are unchanged.
- [ ] Test deployment succeeds before production replacement.

## Upload workflow
- [ ] Built-in tags can be selected.
- [ ] Custom tag can be added, selected and removed.
- [ ] Custom tag is written to `_KaptureIndex.json`.
- [ ] Existing index entries are preserved when a new upload is added.
- [ ] Custom tags already present in the index are offered on later upload sessions.
- [ ] File is stored in the expected department/category folder.
- [ ] Employee Wiki discovers the document and metadata.

## Repository and reader
- [ ] Entire document card opens the in-portal reader.
- [ ] No redundant “Open document” label remains.
- [ ] PDF reader opens representative text-heavy and image-heavy PDFs.
- [ ] Word, Excel and PowerPoint preview uses SharePoint Office embed where available.
- [ ] Unsupported formats retain a safe original-file fallback.

## Super Admin settings
- [ ] Only Site Collection Administrators and approved `Kapture Super Admins` can access settings.
- [ ] Brand and homepage settings save to `_KaptureConfig.json`.
- [ ] Collection add/edit/remove operations save correctly.
- [ ] Synonym mappings save correctly.
- [ ] Employee Wiki consumes supported settings after refresh.
- [ ] SharePoint permissions prevent non-admin writes regardless of UI visibility.

## Feedback Insights
- [ ] Dashboard reads `KaptureWikiFeedback`.
- [ ] SharePoint OData paging retrieves all available records.
- [ ] Summary metrics cover all retrieved feedback records.
- [ ] Article-level list paginates at 10 rows.
- [ ] Recent feedback list paginates at 10 rows.
- [ ] Text, department and vote filters work.
- [ ] Back to Workspace works.
- [ ] Standard employees cannot read other employees' feedback or the insights dashboard data.

## Release decision
- [ ] All critical acceptance checks pass.
- [ ] No existing upload, index, configuration or role functionality regresses.
- [ ] Super Admin and ordinary employee tests are recorded.
- [ ] Production deployment approved.
