# Confidentiality rollout and acceptance tests — v0.6.3.0

## Deployment order

1. Build and deploy Admin Portal v0.6.3.0.
2. Sign in as a Kapture Super Admin and open the repository workspace.
3. Run **Secure existing restricted metadata** once. Review the completion message and any listed failures. Do not proceed as though migration completed if failures are reported.
4. Build and deploy Employee Wiki v1.0.5.26.
5. Test with separate employee accounts before applying confidentiality to production content.

## What the migration does

- Finds documents with unique SharePoint item permissions that still have an entry in `_KaptureIndex.json`.
- Reads their existing role assignments to reconstruct the current group and individual audience.
- Writes a hashed per-document metadata sidecar in `_KaptureSecureMetadata`.
- Initially keeps the sidecar accessible only to Kapture Super Admins, removes the public index entry, then applies the document's current audience to the sidecar.
- Does not change the document's existing permissions.

## Acceptance tests

1. A normal employee can still discover and open Company-wide documents across departments.
2. A Restricted document appears only for an authorised employee/group.
3. An unauthorised employee cannot open the direct SharePoint document URL.
4. An unauthorised employee cannot read the corresponding hashed sidecar URL.
5. The restricted document's title, description, tags and other metadata are absent from `_KaptureIndex.json`.
6. An authorised employee sees the correct title, description, tags, category and Must Read metadata in the Wiki.
7. A Super Admin can open Manage Access and sees the existing audience preloaded from SharePoint role assignments.
8. Changing a Restricted document to a new audience updates both document and sidecar permissions.
9. Changing a Restricted document to Company-wide restores inherited document access, publishes metadata back to `_KaptureIndex.json`, and removes the sidecar.
10. Existing search, suggestions, recommendations, bookmarks, reading progress, document rendering and feedback continue to work.

## Operational limitations

- Confidentiality management remains Super Admin-only in this release. Department Admin permission management is intentionally not enabled until a narrowly scoped SharePoint Manage Permissions model is configured and validated.
- SharePoint must allow the signed-in Super Admin to create the secure metadata folder and manage item-level permissions.
- The `Kapture Super Admins` group must exist. `Kapture Leadership` must exist before applying Leadership Only.
- A failed migration may leave a record removed from the public index and its sidecar restricted to Super Admins. This is fail-closed (metadata is not exposed), but the reported item needs administrator attention.
- Run the existing SPFx build using Node 18.19.0. Source transpilation checks are not a substitute for the complete SPFx production build or live tenant acceptance tests.
