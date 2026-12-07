# Kapture Admin Portal v0.6.3.0 — Protected Confidential Metadata

- Preserves the working SharePoint People Picker from v0.6.2.9.
- Moves metadata for Restricted and Leadership Only documents out of the shared `_KaptureIndex.json` into per-document sidecar JSON files in `_KaptureSecureMetadata`.
- The Admin Portal creates and secures the metadata folder with unique permissions for Kapture Super Admins; individual sidecars receive permissions matching the document audience.
- Company-wide restores document inheritance, publishes metadata to the shared index, and removes the sidecar.
- Existing unique document permissions are read when Manage Access opens, so the current group and individual audience can be reviewed instead of silently defaulting to Company-wide.
- Metadata edits preserve protected sidecars rather than writing restricted records back to the shared index.

## Important rollout notes

- Document confidentiality management remains Super Admin-only in this release. Department Admin permission management is a separate phase because it requires a narrowly scoped SharePoint Manage Permissions design; the UI does not grant those rights by itself.
- The `Kapture Super Admins` group must exist. `Kapture Leadership` must exist before applying Leadership Only.
- Use the new **Secure existing restricted metadata** action once after deployment. It identifies documents with unique SharePoint permissions, stages a Super-Admin-only metadata copy, removes the shared index record, and then mirrors the document audience onto the sidecar. The current SharePoint audience is read from existing role assignments. Review any migration errors before treating rollout as complete.
- This source package has not been compiled against the live tenant. Run the existing Node 18.19.0 SPFx workflow and test direct document and sidecar URLs with authorised and unauthorised accounts before production use.
