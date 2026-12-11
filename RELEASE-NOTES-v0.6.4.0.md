# Kapture Admin Portal v0.6.4.0 — Confidentiality workflow update

## Included
- Added a Super Admin-controlled `departmentAdminConfidentialityManagement.enabled` setting in `_KaptureConfig.json`.
- Added confidentiality selection to the upload workflow: Company-wide, Restricted, and Leadership Only.
- Added directory employee selection for Restricted uploads; at least one employee is required.
- Updated bulk manifest contract to `ConfidentialityLevel` and `AuthorizedEmails` per file. Legacy `Confidential=Yes/No` rows remain readable; legacy group audiences are no longer used for Restricted access.
- Restricted document ACLs are applied to the selected employee accounts plus Kapture Super Admins. Leadership Only uses Kapture Leadership plus Kapture Super Admins.
- Department Admin UI actions are limited to their configured department scope and gated by the Super Admin setting.
- Existing SharePoint solution ID and web part identity are preserved.

## Important deployment/security qualification
Department Admins' existing custom SharePoint permission level was previously designed without `Manage Permissions`. SharePoint REST role-assignment changes generally require permission-management rights. Therefore, enabling the new toggle does not by itself grant the underlying SharePoint capability. Department Admin ACL changes must be tested with a real Department Admin account; if SharePoint returns 403, keep the toggle OFF until an approved, least-privilege permission architecture is implemented. Do not grant broad `Manage Permissions` merely to make the toggle work. The toggle is an application-level control, not a security boundary against a user who independently has SharePoint permission-management rights.

## Build status
Source updated. A production SPFx `.sppkg` has NOT been generated in this environment because the project dependencies are not installed and npm registry access is unavailable. Build and package using Node.js 18.19.0 in the existing GitHub Actions workflow before deployment.
