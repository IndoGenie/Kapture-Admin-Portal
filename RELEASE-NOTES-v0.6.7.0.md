# Kapture Admin Portal v0.6.7.0 — SharePoint bulk-import reliability fix

## Fixed
- Corrected manifest matching for absolute server-relative `SourcePath` values, including URL-encoded SharePoint paths. The matcher now normalises decoded paths and falls back to a single unique filename row even when that row includes `SourcePath`; repeated filenames still require a path-specific match.
- Reworked folder creation to create each child through its existing parent folder's `Folders` collection, rather than passing a full server-relative path to `SP.Web.Folders.Add`. This addresses the secure metadata folder creation failure (404).
- Secure metadata folder provisioning and permission verification now run before any confidential file is copied, so the batch fails safely before copying if the protected metadata location cannot be secured.
- Replaced the primary file-copy operation with `SP.MoveCopyUtil.CopyFileByPath`, using decoded absolute SharePoint URLs and copy options. Retained the legacy `File.CopyTo` operation as a compatibility fallback.
- Verify each destination file exists after the copy request before treating the copy as successful.
- Copy failures now include the SharePoint response details to make tenant-side failures diagnosable.

## Preserved
- Files are copied, not moved; source documents remain unchanged.
- Existing destination files are skipped and never overwritten.
- Confidentiality metadata remains in the Super-Admin-protected sidecar folder; restricted/leadership ACLs continue to be applied to the copied file.
- Company-wide metadata continues to be written to `_KaptureIndex.json`.

## Validation status
- Source-level patch review completed.
- Full SPFx production build and live SharePoint tenant validation are still required. Do not treat this source package as deployed or tenant-verified until the GitHub Actions package build succeeds, the SPPKG is deployed, and a real test batch is verified in Kapture.
