# Kapture Admin Portal v0.4.8.0 — SharePoint data setup

This release adds a Super Admin feedback reporting view. It reads feedback submitted by the Employee Wiki from the `KaptureWikiFeedback` list on the existing Kapture site. It does not create the list automatically.

## Create KaptureWikiFeedback
Create a custom SharePoint list named exactly `KaptureWikiFeedback` with these columns (use the exact internal names):

| Column | Type | Required use |
|---|---|---|
| Title | Single line of text (default) | Article title / SharePoint required title |
| ArticlePath | Single line of text | Stable article path used to group ratings |
| ArticleTitle | Single line of text | Display title |
| Vote | Single line of text | `yes` or `no` |
| Comments | Multiple lines of plain text | Optional employee comment |
| UserEmail | Single line of text | Submitter identity |
| Department | Single line of text | Department context |
| Category | Single line of text | Content category |

## Permissions
- Employees: Add Items. Do not grant general read access to all feedback.
- Employees: item-level permissions should restrict reading/editing to items created by the current user (or use a custom permission level that permits adding without reading others’ records).
- Kapture Super Admins: Read all items.
- Site collection administrators: retain administrative access.
- The Admin Portal dashboard is shown only to recognised Super Admins (site collection administrators or members of `Kapture Super Admins`), but SharePoint list permissions remain the actual data-security boundary.

## Current reporting scope
The dashboard reports only submitted feedback: total responses, Yes/Not yet counts, positive-rating percentage, distinct articles rated, article-level response breakdown, monthly response trend and recent comments. It does not report page views, unique visitors, search terms, reading completion or dwell time because the Wiki does not yet instrument those events.

## Test before rollout
1. Submit one Yes response and one Not yet response from an employee account.
2. Confirm the employee cannot read another employee’s feedback item.
3. Sign in as a Kapture Super Admin and open Feedback insights.
4. Confirm the two test records appear and article totals are correct.
5. Remove test records after validation if required by your data policy.
