# VARGA CANTIERI Desktop — release verification note (non-public)

This file is not published: the build only extracts `verified-public.zip` into `www`.

- Source commit: 22d77ff7f7bf3ad73498e8a4c9587041403725e4 (branch `cantieri-desktop-operativo`)
- Parent / original published source: b5a69aff73a0f143cd3eb05a051d2786eb66cb59
- Artifact: `desktop-package/verified-public.zip`
- SHA-256: 467ac1f0d40f00c563aeb859a5f11c5a585e3ba877b9565e4131e623ba09fc73
- Unpacker verify-only result: `VERIFIED_DESKTOP_ARTIFACT_OK`, 276 files, original runtime files byte-identical
- Intended context: Netlify deploy-preview only (unpacker refuses production)
- Verified on: 2026-12-13

## Desktop presentation overlay — revision 20261213-dc1

- The build still verifies the archive digest above first, then applies the overlay to the unpacked files.
- Added public files: `varga-desktop-console.css` (sha256 d42f484465833efc7e5527c56db168601dcdb167fcc4e5ff95fd8156c1ca82b1) and `varga-desktop-console.js` (sha256 30832dbb9cc00c395edcbabf8db5c7d7b35118b0ffaf6e95083fc1ae0191070d).
- Restored original asset: `assets/trattore-oggi-non-si-lavora.webp` (sha256 1586ad8713fe0255730a56fc63a8f398f502059c39c863221fb2a6ca606bedf3, same as original commit b5a69aff). It is referenced by app.js but was missing from the archive.
- index.html: only adds `<meta name="varga-desktop-presentation" content="20261213-dc1">`, one stylesheet link (desktop media query) and one deferred script at the end of body. The unpacker checks that removing those tags gives back the archived index.html byte for byte, and that native-android-runtime.js -> app.js -> fatto-button-immediate.js remain classic, ordered scripts.
- All other 275 archived files are checked to be byte-identical after the overlay. The final publish set must be exactly archive + 2 overlay files + 1 restored asset.
