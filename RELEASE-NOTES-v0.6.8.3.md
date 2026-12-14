# Kapture Admin Portal v0.6.8.3

## Consolidated correction release

- Replaced the protected-metadata `AddStubUsingPath` + separate content PUT sequence with the SharePoint REST ResourcePath `Files/AddUsingPath` content-bearing create request.
- Retained classic `Files/add` as a compatibility fallback, with both response status and response details surfaced on failure.
- Retained protected metadata sidecars, preflight, item-level unique permissions, authorised-email validation, and rollback behaviour. No confidentiality checks were removed.
- Replaced ambiguous source discovery in GitHub Actions with an exact v0.6.8.3 archive path. The workflow fails if the archive is absent and never falls back to extracted/older repository source.
- Validates package.json, solution version, and web-part manifest version before installing dependencies.
- Retains Node.js 18.19.0 and artifact verification/upload.

## Validation status

Static source and version validation are performed on the release package. A successful tenant import, SharePoint permission verification, and GitHub Actions SPPKG build require the Indovance SharePoint tenant and repository workflow run; they are not claimed by this package.
