# Admin Portal v0.6.2.0 — shared knowledge renderer integration

- Added the same KaptureKnowledgeRenderer source module used by Employee Wiki.
- Admin document preview now uses the shared renderer for PDF, DOCX, XLSX, CSV, PPTX, ODT/ODS/ODP, TXT and Markdown.
- Removed Office iframe preview for supported formats.
- Added inline SharePoint video playback for browser-supported video codecs.
- Added matching article, table, visual, slide and video presentation styles.
- Added Mammoth, XLSX and JSZip dependencies required by the shared renderer.
- Existing SharePoint solution and web-part IDs preserved.
- Full SPFx build and tenant validation pending.
