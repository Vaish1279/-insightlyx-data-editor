# Insightlyx — Firebase setup (one-time)

This package includes the existing data workspace plus Firebase email/password authentication, email verification, private per-user activity and saved report history, account profiles, a restricted admin view, reviews, a best-effort single-device lease, and PWA install files. Firebase is not preconfigured: each owner must create their own Firebase project and paste their own web config. The ZIP cannot contain your private project credentials.

## A. Create your Firebase project
1. Open https://console.firebase.google.com/ and sign in with the Google account you want to own Insightlyx.
2. Click **Add project**. Name it `insightlyx` (or your preferred name). You can disable Google Analytics for this first setup.
3. In the project overview, click the **Web** (`</>`) icon, register an app named `Insightlyx Web`, and copy the Firebase config object.
4. Open `firebase-config.js` in this ZIP. Replace every placeholder with the exact values from Firebase. Keep the quotes and commas. Do not publish service-account private keys or Admin SDK credentials.

## B. Turn on email/password sign-in
1. Firebase Console → **Build → Authentication → Get started**.
2. Open **Sign-in method** → **Email/Password** → Enable the Email/Password option → Save.
3. In Authentication → **Settings → Authorized domains**, add your deployed Vercel domain (for example `your-project.vercel.app`).
4. In Authentication → **Templates**, check the email verification template and set the sender/name if available.

## C. Create Firestore and apply privacy rules
1. Firebase Console → **Build → Firestore Database → Create database**.
2. Choose Production mode. Select a nearby region carefully; region choice is difficult to change later.
3. Open the **Rules** tab. Replace the starter rules with the full contents of this ZIP's `firestore.rules`, then click **Publish**.
4. The rules enforce account separation: a normal user can read only their own profile, activity, sessions and reviews. Only a user with the trusted Firebase custom claim `admin: true` can read all user records and reviews. Users cannot grant themselves admin status.

## D. Create your first admin account
1. Deploy the website and use **Create account** to register your own email as a Personal or Business account.
2. Verify the email using the link Firebase sends. Sign in once so your Firestore user profile is created.
3. In Firebase Console → Project settings → **Service accounts**, generate a private key. Download it to a private folder on your computer, NOT inside the website folder or GitHub repository. Keep it secret.
4. Install Node.js if it is not already installed. Open a terminal in the project root folder and run:
   - `npm init -y`
   - `npm install firebase-admin`
5. Run the included script with your own email and the path to the downloaded key:
   - `node set-admin.mjs your-email@example.com C:/private-folder/service-account.json`
   Use the actual path on your computer. The service-account JSON is a secret. Never upload it.
6. Sign out of Insightlyx and sign in again. Your top bar should now show the Admin icon. The Admin Dashboard is hidden from regular users and protected by Firestore custom claims.

## E. Deploy Firestore rules (optional CLI method)
The simplest method is pasting `firestore.rules` in the Firebase Console as described above. If you prefer Firebase CLI, install it with `npm install -g firebase-tools`, run `firebase login`, then from the project root run `firebase use --add` to select the project and `firebase deploy --only firestore:rules`.

## F. Deploy the website to GitHub + Vercel
1. Extract this ZIP. Keep `index.html`, `styles.css`, `app.js`, `firebase-auth.js`, `firebase-config.js`, `manifest.json`, `sw.js`, both icons, `firestore.rules`, and `README.md` together in the repository root. Keep `set-admin.mjs` in the repository root, but never commit the service-account JSON key.
2. Edit `firebase-config.js` first. Commit the files to your GitHub repository.
3. In Vercel, import the repository. Choose the static/Other preset; no build command is required and the output directory is `.`.
4. Deploy, then add the final Vercel domain in Firebase Authentication → Authorized domains.
5. Open the HTTPS deployment, create a test account, verify email, and test that the user can see only their own profile/history.

## Privacy and account separation
- Firestore rules are the actual access-control boundary; hiding a button is not security.
- User profile, activity, and review documents are stored under their own UID or carry their own UID and are protected by Firestore rules. A normal account cannot query another user's records successfully.
- The admin view requires a Firebase custom claim granted with the Admin SDK. A user cannot set this claim from the browser.
- Raw uploaded files and working sheets remain in the browser under a UID-specific local storage key. They are not uploaded to Firestore. Admin activity records include dataset name, row/column counts, column names, operation name, query/code excerpt and timestamps, not the full raw rows. This avoids silently uploading a user's potentially sensitive dataset.
- Firebase Authentication keeps the login session; the app does not store readable passwords. Do not add password-saving code.
- The single-device feature uses a Firestore session lease with a two-minute expiry and periodic heartbeat. It blocks normal second-device sign-ins while the first lease is active. Browser storage can be cleared and browser shutdown events are not guaranteed; for strict enterprise device enforcement, use a trusted Cloud Function/device attestation rather than relying only on a browser-generated device ID.
- A browser tab closing cannot reliably display a mandatory review prompt. Users can submit a required 1–5 star rating from **Reviews**; suggestions are optional. The app cannot guarantee a prompt after every browser close.
- PWA shell assets are cached for installation/offline launch. Firebase login, email verification, Firestore history, Python runtime, SQL engine, Excel parsing and external libraries still need internet. Offline mode does not bypass authentication.

## Test checklist before sharing publicly
- Test a personal account and a business account with two different email addresses.
- Confirm each account sees only its own profile, activity and reviews.
- Confirm a normal user cannot open the Admin Dashboard and cannot read another UID's Firestore documents (test with Firestore Rules Playground or emulator).
- Confirm the Admin icon appears only after the custom claim is granted and a fresh sign-in.
- Test email verification, password reset, logout, a second-device sign-in, and the two-minute lease expiry.
- Test CSV/XLSX import, editing, cleaning, statistics, pivot, charts, Python, SQL, exports and PWA install on the deployed HTTPS domain.


## Saved reports and user history (final update)
After replacing the project files, open Firebase Console → Firestore Database → Rules, replace the rules with the supplied `firestore.rules`, and click **Publish**. The new `/users/{uid}/reports/{reportId}` subcollection stores report exports (up to about 700 KB of text per report). Users can view/download their own reports and soft-delete them from their history. Soft deletion sets `deletedByUser=true`; it does not erase the report document, so an administrator with the Firebase custom claim `admin=true` can still view and download it. Admin access is enforced by Firestore Rules, not by a frontend role flag.

Only report exports generated after this update are saved to cloud report history. Existing activity records and old device-local downloads are not automatically migrated. Large files remain downloadable locally but are not uploaded to Firestore.
