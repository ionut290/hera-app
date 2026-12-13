# Unified preview — pre-deploy verification note (non-public, outside `www`)

Date: 2026-12-13. Base commit: `a4e59b987c8ce4596d07438a46b105a79d867038` (branch `varga-unified-preview`).
Scope: separate Netlify **Deploy Preview only**. Not production, no promotion, no merge.

Checked before deploy, from the committed files:

- `unified-portal/accepted-review.zip` SHA256 = `ebe204ddb5e29a0ad05c47b10272b7024d2be2ffb82f06aaa15b4d4747e570d3`.
- `python3 scripts/unpack-unified-preview.py --verify-only` → `UNIFIED_ACCEPTED_PACKAGE_OK … 361`.
- The archive's original runtime files (app.js, firebase-config.js, auth-login-fix.js,
  fatto-button-immediate.js, native-android-runtime.js, approval-access.js) are byte-identical to the branch files.
- `netlify/functions/`, `package.json` and `package-lock.json` are identical to `origin/main`.
- The archive has no `_headers`, `_redirects`, rules, functions or zip files. The review manifest is not extracted into `www`.

These checks did not use real data, log in or modify Firebase.
