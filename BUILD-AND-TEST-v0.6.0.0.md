# Build and controlled test — v0.6.0.0

1. Upload the source ZIP contents to the existing Admin Portal GitHub repository (replace source files; do not create a new SPFx solution).
2. Confirm GitHub Actions uses Node 18.19.x and completes `gulp clean`, `gulp bundle --ship`, and `gulp package-solution --ship`.
3. Download the generated `solution/kapture-admin-portal.sppkg` artifact.
4. Deploy first to the Kapture test app catalog/site.
5. Test with a Super Admin: edit metadata on a non-sensitive test document; confirm `_KaptureIndex.json` changed and the Employee Wiki displays updated description/tags/category.
6. Test with a department admin: confirm edit controls and allowed department scope; verify an attempt to assign another department is rejected.
7. Run Re-index missing metadata and verify existing source files are unchanged.
8. Test collection document selection and publish; confirm the Employee Wiki collection opens the selected files.
9. Test feedback insights pagination, filtering, and Back to Workspace.
10. Only after these checks, plan production deployment.
