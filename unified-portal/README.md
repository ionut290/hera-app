# VARGA GESTIONALE UNIFICATO — review candidate

Source pins: Cantieri Desktop 5de4105e2e6ea17eed024dda9aaa2a61665597e9; Gestionale 783c3bf896c3491e12ebbe809e17f0fe5e71a044.
Single site /gestionale/ for administration and / for operational desktop. No iframe or merged JS globals. Shared Firebase default Auth app name in the integrated copy only; original access and approval gates are retained. The existing original auth providers and rules are unchanged. Existing account sessions on other origins do not migrate. Verify Google/email/Apple availability, account switching, logout across pages and real workspace permissions before release. Gestionale's original login supports Google/email; Apple remains unverified for the combined entry.

The review build copies the accepted Cantieri archive plus its tested desktop overlay and browser assets of Gestionale. It changes only the integrated copy's authentication namespace, cross-module navigation, and the SW path exclusion for Gestionale. Both applications keep original data models and synchronization. Navigation asks the user to confirm changes are saved; no automatic write or transfer token is introduced. Existing server functions are untouched. No production data migration or local cache import. The default workspace is preserved; check actual workspace before any operation.

Review CI runs no production access. The artifact is not a public deploy. Netlify build is blocked on this integration branch until explicit release checks; keep main and currently published sites untouched. No VARGA WORKS changes.
