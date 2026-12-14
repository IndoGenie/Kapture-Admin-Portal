# Build and tenant acceptance — v0.6.8.1

Use Node.js 18.19.0.

```bash
npm install --no-audit --no-fund
npx gulp clean
npx gulp bundle --ship
npx gulp package-solution --ship
```

Expected package: `sharepoint/solution/kapture-admin-portal.sppkg`.

Acceptance sequence:
1. Import one Company-wide Mechanical document.
2. Import one Restricted test document with `virendra.upadhyay@indovance.com`.
3. Verify the `_KaptureSecureMetadata` sidecar file exists and has unique permissions.
4. Verify the document itself has unique permissions and the authorised/unauthorised accounts behave correctly.
5. Only then import the remaining Mechanical folders and repeat for other departments.

Do not treat source packaging or SPPKG upload alone as proof of tenant-level permission correctness.
