# Kapture Admin Portal — v0.6.8.0

## SharePoint bulk-import and confidentiality correction

- Removed the unsupported attempt to break role inheritance on the `_KaptureSecureMetadata` folder. Some SharePoint tenants return HTTP 404 for the folder `ListItemAllFields/breakroleinheritance` operation even though the folder exists.
- The `_KaptureSecureMetadata` folder is now provisioned under the repository root and inherits repository permissions. It contains only opaque, SHA-256-named JSON sidecars.
- Each confidential sidecar file receives its own unique SharePoint permissions, granting Kapture Super Admins and only the authorised document audience. The imported document itself also receives its own unique permissions.
- The shared `_KaptureIndex.json` continues to exclude Restricted and Leadership Only metadata.
- Company-wide imports do not depend on confidential sidecar provisioning.
- Preserves the existing department and Operations sub-department destination structure and the Excel manifest mapping for all configured departments.
- Makes the SharePoint import dialog's selected-file list flexible and keeps the Import action visible at normal browser zoom levels.

## Security note

The sidecar folder inherits repository permissions, but its JSON sidecar files are individually permission-trimmed. Do not manually add confidential information to this folder. Validate Restricted and Leadership Only access with authorised and unauthorised test accounts before production rollout.
