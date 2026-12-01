# Kapture Admin Portal v0.5.0.0

## Scope
Consolidated Admin Portal improvements based on v0.4.8.1. Employee Wiki and Admin Portal remain separate SPFx applications. Existing SharePoint site, repository folder, solution ID, web-part ID, `_KaptureIndex.json` upload workflow and `_KaptureConfig.json` settings store are preserved.

## Included in this source release
- Upload form supports custom document tags in addition to the built-in suggestions. Custom tags are stored in the document's `_KaptureIndex.json` metadata and rediscovered from the index for later uploads.
- Repository document cards are single, accessible click targets; the redundant “Open document” label is removed.
- Feedback Insights includes a Back to Workspace action.
- Article-level feedback is paginated at 10 articles per page.
- Recent employee feedback is paginated at 10 records per page and supports text, department and vote filters.
- Feedback list retrieval follows SharePoint OData next links in batches rather than relying on a single `$top=5000` request.
- Platform Settings adds management of Employee Wiki collections and search synonym mappings, alongside existing brand and homepage settings.
- Collection settings support title, description, optional department/category, document paths and must-read designation.
- Existing PDF/Office preview experience and reader presentation are retained. The Admin Portal continues to use its own implementation; this release does not claim a shared React reader component across the two SPFx projects.
- Feedback list documentation corrected to `KaptureWikiFeedback`.

## Configuration compatibility
The Employee Wiki source supplied alongside this work supports the existing brand/homepage fields, `synonyms` and `collections` in `_KaptureConfig.json`. Other reader controls or homepage modules not consumed by that Employee Wiki version are not represented as configurable controls here.

## SharePoint dependencies
- Existing repository: `Shared Documents/Kapture Knowledge Repository`
- Existing metadata index: `_KaptureIndex.json`
- Existing portal configuration: `_KaptureConfig.json`
- Existing feedback list: `KaptureWikiFeedback`

No new SharePoint list is introduced by this release.

## Verification
- TypeScript/TSX transpilation syntax check: passed using the available TypeScript compiler.
- JSON parsing: passed for package, solution and web-part manifests.
- ZIP integrity: to be checked after packaging.
- Full SPFx type-check, production bundle and `.sppkg` packaging: pending. The project requires Node `>=18.17.1 <19.0.0`; the available environment has Node 22.16.0. Run the existing GitHub Actions workflow using Node 18.19.0 before deployment.
- Live SharePoint tenant testing: pending.

This ZIP is a source release, not an App Catalog `.sppkg`.
