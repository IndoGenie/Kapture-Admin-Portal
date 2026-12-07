# Kapture Admin Portal v0.6.3.1 — Admin Maintenance UI

## Changes
- Removed **Secure existing restricted metadata** from the Repository documents header to restore the repository header alignment.
- Relocated the migration action to **Platform settings → Admin maintenance**, visible only to Kapture Super Admins.
- Added guidance explaining that migration is only required for documents that were already confidential before protected metadata was introduced.
- Preserved the migration handler and protected metadata workflow without changing its permission logic.
- Kept **Re-index missing metadata** in the repository header.
- Preserved the existing People Picker and all other Admin Portal functionality.

## Build
Run the existing GitHub Actions SPFx build using Node.js 18.19.0. This source package has not been compiled against the live SharePoint tenant in this environment.
