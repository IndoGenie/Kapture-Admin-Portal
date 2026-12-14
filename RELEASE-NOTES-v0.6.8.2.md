# Kapture Admin Portal — v0.6.8.2

## Critical fix: confidential metadata sidecar creation

- Corrected the SharePoint REST ResourcePath file-creation operation. The previous release called `Files/AddUsingPath`, which is a CSOM method name and is not the documented REST creation endpoint; this produced the repeated `404 File Not Found` during protected metadata creation.
- Uses the documented REST `Files/AddStubUsingPath` endpoint to create the sidecar file stub, then writes the JSON bytes to the file content endpoint using `POST` + `X-HTTP-Method: PUT`.
- Verifies that the protected metadata file exists and that its stored byte length matches the JSON payload before applying item-level permissions.
- Removes an empty stub if the content write fails. The importer remains fail-closed for confidential documents: a source document is not reported as imported unless protected metadata and document permissions are applied.
- Retains the classic `Files/add` fallback for tenants where the ResourcePath endpoint is unavailable.
- Applies to all configured departments and Operations sub-departments.

## Build workflow correction

- Removes the npm cache configuration that previously failed because the source ZIP does not contain a `package-lock.json`.
- Keeps Node.js 18.19.0 and installs dependencies directly before building.
- Verifies the generated SPPKG archive and uploads it as a GitHub Actions artifact.

## Tenant validation still required

A successful package build does not prove tenant-specific SharePoint permissions. After deployment, first import one Company-wide test file and one Restricted Work Order Form; verify the metadata sidecar and both ACLs before bulk importing the remaining documents.
