# Kapture Admin Portal v0.6.3.2 — Settings terminology clarification

## Changes
- Renamed the Employee Wiki configuration checkbox from **Show topic discovery** to **Show curated knowledge collections**.
- The setting continues to control the existing `showTopics` configuration flag and the Employee Wiki curated collections section. No runtime behaviour or stored configuration key has changed.
- Includes the v0.6.3.1 Admin Maintenance UI: the secure-existing-metadata migration action remains under Platform settings → Admin maintenance and is removed from the repository header.
- Preserves the working People Picker and confidentiality workflows.

## Compatibility
- Existing `_KaptureConfig.json` values remain compatible; no migration or SharePoint data change is required for this label update.
- Employee Wiki does not require a new deployment for this Admin Portal label change.

## Build
Run the existing GitHub Actions SPFx build with Node.js 18.19.0. This source ZIP has not been compiled against the live SharePoint tenant in this environment.
