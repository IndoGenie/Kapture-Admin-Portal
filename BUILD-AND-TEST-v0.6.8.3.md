# Build and tenant validation — v0.6.8.3

1. Commit the source archive `Kapture-Admin-Portal-SPFx-Source-v0.6.8.3.zip` to the repository root.
2. Replace `.github/workflows/build.yml` with the workflow included in this release at `.github/workflows/build.yml`.
3. Push to `main` or run the workflow manually. The workflow accepts only the exact archive and stops if it is missing.
4. Download the `kapture-admin-portal-sppkg-v0.6.8.3` artifact only after the workflow succeeds.
5. Deploy the SPPKG to the tenant app catalog and update the Kapture Admin Portal web part.
6. Tenant pilot: import one Company-wide Mechanical document; verify destination file and repository visibility. Then import one Restricted Work Order Form with `virendra.upadhyay@indovance.com`; verify sidecar file, unique permissions, authorised access, and denied access for an unauthorised account.
7. Only after both pilots pass, proceed with bulk Mechanical and other department imports.

A local static check does not establish tenant API success, SharePoint ACL correctness, or a successful SPPKG build.
