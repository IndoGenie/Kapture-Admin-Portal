# Kapture Admin Portal v0.6.2.2 — Video repository and metadata editor fix

- Fixed SharePoint video preview URL construction by using tenant origin + server-relative URL, enabling the browser to request the correct media file.
- Selecting a batch containing only video files automatically sets category to `Video & Recorded Sessions`.
- Saving metadata now moves the SharePoint file into the repository folder matching its department, Operations sub-department (when applicable), and category; the `_KaptureIndex.json` key is updated to the new server-relative path. This prevents a video categorized as Video & Recorded Sessions from remaining physically under Training Material.
- Replaced the metadata editor's non-scrollable full-screen reader shell with a dedicated scrollable dialog and sticky Save area.
- Existing solution and web-part IDs are preserved.

Validation: TypeScript TSX syntax transpilation passed. Full SPFx production bundle/package was not run in this environment (SPFx requires Node 18; available runtime is Node 22). Test the SharePoint move operation and MP4 playback in the tenant after the GitHub Actions build.
