# Kapture Admin Portal v0.5.0.0 — SharePoint setup and verification

## Existing SharePoint resources retained
- Site: `https://teknovance.sharepoint.com/sites/Kapture`
- Repository: `Shared Documents/Kapture Knowledge Repository`
- Metadata index: `_KaptureIndex.json` at repository root (created on first successful metadata write if absent)
- Portal configuration: `_KaptureConfig.json` at repository root (created when a Super Admin first publishes settings)
- Feedback list: `KaptureWikiFeedback`

No additional SharePoint list is required for this Admin Portal release.

## Feedback list
The Admin Portal reads `KaptureWikiFeedback` using these fields: `Title`, `ArticlePath`, `ArticleTitle`, `Vote`, `Comments`, `UserEmail`, `Department`, `Category`, and `Created`.

Employees need permission to add feedback items. Approved Super Admins need permission to read all feedback items. Configure item-level permissions so employees cannot read other employees' feedback. Verify this with a standard employee account; frontend filtering is not a security boundary.

## Upload and metadata verification
1. Confirm the repository folder exists and the uploader has write access to the target department/category folders.
2. Upload one test document with a department, category, description and at least one custom tag.
3. Confirm the file exists in the expected SharePoint folder.
4. Open `_KaptureIndex.json` and confirm the uploaded file's server-relative URL is a key and its metadata includes department, category, description, tags and updated timestamp.
5. Refresh the Admin Portal repository and confirm the file appears.
6. Refresh Employee Wiki and confirm the document is discovered, metadata is visible and the document opens.
7. Verify access using an employee who does not have permission to the target folder.

## Platform settings verification
1. Sign in as a SharePoint Site Collection Administrator or member of the `Kapture Super Admins` group.
2. Open Platform Settings.
3. Add/edit a collection and a synonym mapping.
4. Publish settings and inspect `_KaptureConfig.json`.
5. Refresh Employee Wiki and confirm its supported collection and synonym configuration is consumed.
6. Confirm an ordinary employee cannot access the Admin Portal settings controls and cannot write `_KaptureConfig.json` through SharePoint REST.

## Feedback Insights verification
1. Open Feedback Insights as a Super Admin.
2. Confirm totals reflect all retrieved pages, not only the visible page.
3. Confirm article-level pagination shows 10 records per page.
4. Confirm recent feedback pagination shows 10 records per page.
5. Test search, department and vote filters.
6. Confirm Back to Workspace returns to the Admin Portal workspace.

## Important security note
UI role checks are convenience controls only. SharePoint permissions on the repository, JSON files and feedback list remain the actual security boundary. Do not grant employees write access to the portal configuration or broad read access to other employees' feedback.
