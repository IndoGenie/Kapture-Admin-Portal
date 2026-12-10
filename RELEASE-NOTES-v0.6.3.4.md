# Kapture Admin Portal v0.6.3.4

## Build fix
- Fixed TypeScript TS2345 errors in confidential bulk-upload processing by explicitly typing the deduplicated authorised SharePoint group and email arrays as `string[]`.
- No runtime behaviour or SharePoint permission policy was intentionally changed in this build-fix release.

## Build status
- Source-level correction applied to the two call sites reported by GitHub Actions.
- Full SPFx compilation must be confirmed by the repository's GitHub Actions workflow using Node.js 18.19.0.
