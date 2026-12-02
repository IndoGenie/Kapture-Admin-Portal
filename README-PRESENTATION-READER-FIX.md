# Kapture Admin Portal — presentation reader update (v0.4.8.2)

## What changed
- PPT/PPTX previews in Admin Portal use the same SharePoint native Office presentation renderer and matching in-portal presentation stage as Employee Wiki.
- The presentation is not reconstructed from extracted text; original slide layout, images, diagrams, fonts, and order are retained by the Office renderer.
- The route is extension-based, so future `.ppt` and `.pptx` uploads use the same reader automatically.
- Added a responsive presentation stage and full-screen/open-view fallback.

## Important runtime requirement
The embedded renderer is SharePoint/Office's `Doc.aspx?action=embedview` experience. The administrator must have permission to the source file, and the SharePoint tenant/browser must permit Office document embedding. No file is copied or permission is broadened by this change.

## Build
Use Node.js 18.19.x (SPFx 1.20 toolchain; package engine is `>=18.17.1 <19.0.0`). From this folder:

```bash
npm ci
npm run release
```

Expected package: `sharepoint/solution/kapture-admin-portal.sppkg` (the exact output path is governed by `config/package-solution.json`).
