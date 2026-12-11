# Insightlyx — Premium Data Workspace

Insightlyx is a browser-based data analysis workspace with CSV/TXT/JSON/Excel import, multi-sheet editing, cleaning, descriptive statistics, pivot summaries, charts, Pyodide/Pandas Python Lab, DuckDB-Wasm SQL Playground, and exports.

## Files
- `index.html`, `styles.css`, `app.js` — workspace UI and data tools.
- `firebase-auth.js`, `firebase-config.js` — Firebase authentication and account data. Replace config placeholders before deployment.
- `firestore.rules` — per-user data isolation and admin-only access rules.
- `set-admin.mjs` — local-only helper to grant the first admin custom claim. Keep service-account credentials outside this repository.
- `manifest.json`, `sw.js`, `icon-192.svg`, `icon-512.svg` — installable PWA shell.
- `FIREBASE_SETUP.md` — beginner-friendly Firebase, admin, privacy and Vercel setup.

## Quick start
1. Read `FIREBASE_SETUP.md` first.
2. Create a Firebase project and enable Email/Password Authentication + Firestore.
3. Paste your Web App config into `firebase-config.js`.
4. Publish `firestore.rules` in Firebase Console.
5. Deploy the root folder to Vercel using the static/Other preset.
6. Register and verify your own account, then grant it the admin custom claim using the included Admin SDK script.

## Account and privacy design
- Email/password signup, email verification, password reset and logout use Firebase Authentication.
- Personal and Business account types are saved in the user's Firestore profile.
- Profiles, activity logs, sessions and reviews are scoped to Firebase Auth UID.
- Firestore rules allow regular users to read only their own data. The admin dashboard requires the trusted custom claim `admin: true`.
- Local workbook snapshots use a UID-specific localStorage key; one account's workbook is not loaded into another account's workspace.
- Raw dataset rows remain on the user's device. Cloud activity records store dataset metadata, operation names and limited SQL/Python excerpts, not full raw datasets.
- Browser login persistence is managed by Firebase; passwords are never saved as readable text by the app.
- Session lease supports normal one-device-at-a-time behavior with a two-minute expiry. See the limitations in `FIREBASE_SETUP.md`.

## Existing analysis features
- CSV/TXT, JSON and XLSX/XLS import.
- Multi-sheet editor, rename/add/delete columns, row editing, search, sort and undo.
- Missing-value treatments, duplicate/empty-row removal and trimming.
- Descriptive statistics, pivot summaries and Chart.js visualizations.
- Python Lab uses Pyodide with Pandas/NumPy.
- SQL Playground uses DuckDB-Wasm and registers the current sheet as `dataset`.
- CSV/JSON export, chart image export and printable PDF via browser print.

## Important limits
- Firebase config and Firestore rules must be configured by the project owner; this ZIP cannot be a live connected product without those project-specific steps.
- The included admin script requires a private Firebase service-account key. Keep that key outside the repository and never share it.
- Browser close cannot reliably trigger an interactive review prompt. The user can submit a required star rating from the Reviews page; suggestion text is optional.
- The device lease is a practical browser-level restriction, not high-assurance device attestation. Strict enforcement requires a trusted backend function and a more robust device identity approach.
- Offline PWA launch is supported for cached shell assets. Authentication, Firestore, Python, SQL and CDN libraries require internet.
- Raw uploaded datasets are not cloud-synced; the local workbook is kept separately per signed-in UID in that browser. Export a backup when needed.

## Deployment
Vercel static deployment: repository root contains `index.html`; no build command is required. Add the Vercel HTTPS domain to Firebase Authentication → Authorized domains.


### Saved report history
CSV, JSON and analysis-summary exports are saved to the signed-in user's Firestore `reports` subcollection when their size is within the configured limit. In My History, the user can view, download or soft-delete a report. Soft-deleted reports remain available to an administrator whose Firebase ID token has the `admin: true` custom claim. Publish the included `firestore.rules` before testing this feature. Existing locally stored exports are not automatically migrated.
