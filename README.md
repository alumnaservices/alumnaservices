# Job Log: Setup

Two parts. Both are free.
- **Backend**: a Google Apps Script attached to the owner's Google Sheet. It writes rows and saves photos to Drive.
- **App**: 5 static files hosted on GitHub Pages. This is the URL the workers bookmark.

## 1. Backend (owner's Google account)

1. Open the Google Sheet and go to **Extensions → Apps Script**.
2. Delete the starter code and paste in everything from `Code.gs`. Save.
3. At the top, pick **setup** from the function dropdown and click **Run**. Approve the permissions (Sheets + Drive). If Google shows "unverified app", click Advanced, then Go to project.
   - This adds **Photos** and a hidden **Submission ID** column to *Job Log Tracker*.
   - It fills in missing IDs on the old rows.
   - It creates a **Settings** tab (Workers, Equipment, Owner, Owner PIN).
   - It creates a **Job Tracker Photos** folder in Drive, with one subfolder per job.
4. Open the **Settings** tab and change the **Owner PIN** (cell D2) from `1234`.
5. Click **Deploy → New deployment**. For the type, choose **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Click Deploy and copy the **Web app URL** (it ends in `/exec`).

## 2. App (GitHub Pages)

1. In `index.html`, replace `PASTE_YOUR_WEB_APP_URL_HERE` with the `/exec` URL.
2. Create a public GitHub repo (e.g. `joblog`) and the repo root holds the app files (`apps-script/` is not used by the site).
3. Go to Repo **Settings → Pages**, set Source to `main` branch, `/ (root)`, and save. After about a minute the app is live at `https://<username>.github.io/joblog/`.
4. Text that link to the crew.
   - **iPhone:** open it in Safari, then Share → **Add to Home Screen**.
   - **Android:** open it in Chrome, then ⋮ → **Add to Home screen** / **Install app**.

## Day-to-day

- **Add or remove workers or equipment:** edit the columns in the **Settings** tab. Phones pick up the change the next time the app opens.
- **Owner:** tapping the owner's name asks for the PIN once per phone. This unlocks the **Entries** tab (filter, see photos, edit, delete, mark billed). New entries from the owner can also be marked Billed.
- **No signal:** entries and photos are saved on the phone, and an orange "N waiting" badge shows. They send by themselves once there is signal and the app is open. Tap the badge to send now. A red badge means the server refused an entry; tap it to see why.
- **Photos:** each photo is shrunk to about 1600px and saved in Drive under *Job Tracker Photos/<Job>*. Links go in the Photos column. Anyone with a photo link can view it. Deleting an entry moves its photos to the Drive trash.

## Updating the code later

- **Code.gs:** after editing, go to **Deploy → Manage deployments → ✏️ → Version: New version → Deploy**. This keeps the same URL.
- **index.html:** after changing it, also bump `VERSION` in `sw.js` (`jt-v1` → `jt-v2`) so phones get the update.

## Notes

- Retire the AppSheet app once this is live. The two new columns may confuse it otherwise.
- The `/exec` URL is the only "key" to the backend. Anyone who has it can add entries, but only the owner PIN can view, edit, delete or bill.

## Local testing

```
cd alumna
python3 -m http.server 8080
```
Open http://localhost:8080 (the service worker and offline mode work on localhost). To test from a phone on the same Wi-Fi, open `http://<your-mac-ip>:8080`. Offline caching won't run there because it needs https or localhost; everything else works.
After editing index.html, hard-refresh (or bump `VERSION` in sw.js) so the service worker doesn't serve the old copy.
