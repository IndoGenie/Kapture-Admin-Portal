# Kapture Admin Portal v0.6.0.0 — source candidate

## Included
- Edit existing document metadata from Repository Documents without re-uploading or moving the SharePoint file.
- Metadata changes update `_KaptureIndex.json` and are consumed by the current Employee Wiki metadata-index reader for department, sub-department, category, description and tags.
- Super Admin action to add missing index entries for discovered repository documents; it does not upload or modify source documents.
- Curated collection document picker backed by the loaded repository, with department/category filtering and retained server-relative paths.
- Existing platform settings and feedback insights retained.
- Feedback insights include article-level and recent-feedback pagination/filtering from the current source.

## Important validation status
This is a source ZIP intended for the existing GitHub Actions SPFx build. A production `.sppkg` has **not** been generated or validated in this environment: the available runtime is Node 22, while this SPFx project requires Node 18 (`>=18.17.1 <19.0.0`), and the project dependencies are not installed. Run the repository GitHub Actions workflow and confirm a successful build before uploading the package to the SharePoint App Catalog.

## Compatibility
- Existing solution ID and web-part ID are preserved.
- SharePoint remains the permissions boundary.
- Original files and paths are not changed by metadata editing or re-indexing.
- `_KaptureIndex.json` and `_KaptureConfig.json` remain in the existing repository root.
