# RefSpace PWA

A plain, installable Progressive Web App synced two-way with your **`Literature_Library`** Google Sheet.

## What It Does
- **From Spreadsheet → App:** Pulls all papers (`Title`, `Authors`, `DOI Link`, `Journal`, `Publish Date`, `Citation Key` + clickable Google Drive PDF link, `Status`, `Type`, full `Abstract`, and `Keywords & Notes`). Whenever you add new papers in `Literature_Library`, click **Sync** (or reopen the app) to load them.
- **From App → Spreadsheet:** Add, edit, or delete entries in **`Keywords & Notes`** (and optionally update **`Status`**) directly in the app — every change writes straight back to the matching row's tail columns (`J, K, L, ...`) in Google Sheets.
- **Search & Filter:** Defaults to searching across **`Keywords & Notes` + `Abstract`** (with a one-click toggle to search **All Fields**), supports multi-word queries and `"quoted phrases"`, highlights matches, and filters by `Status`, `Type`, `Journal`, `Year`, or clicked keyword.

## Step 1 — Activate Two-Way Google Sheets Sync (2 minutes)
1. Open your **Literature_Library** spreadsheet in Google Sheets.
2. Go to **Extensions → Apps Script**.
3. Replace any starter code with the full contents of [`apps_script/Code.gs`](./apps_script/Code.gs).
4. On line 16, change `API_SECRET = "CHANGE_ME_TO_YOUR_PIN"` to your own secret passphrase/PIN, then click **Save** (`Ctrl+S`).
5. Click **Deploy → New deployment**:
   - **Select type:** Web app
   - **Execute as:** Me
   - **Who has access:** Anyone *(required so the PWA can call it without OAuth expiry; access is protected by your `API_SECRET`)*
6. Click **Deploy**, authorize once, and copy the **Web app URL** (ends in `/exec`).

## Step 2 — Run Locally or Host Online (Free)
Because this PWA uses zero build tools, you can host the `ref_pwa` folder directly on any static host:
- **Local preview:** Run `python -m http.server 8799` inside `this folder` and open `http://localhost:8799`.
- **Deploy as a real installable PWA (phone + desktop):**
  - Push `ref_pwa` to a GitHub repo and enable **GitHub Pages**, **Cloudflare Pages**, **Netlify**, or **Vercel** (zero build command, publish directory `.`).
  - Open the HTTPS URL on desktop Chrome/Edge or mobile Safari/Chrome and choose **Install App** / **Add to Home Screen**.

## Step 3 — Connect the App
Click **Settings** in the top-right of RefSpace, paste your **Web App URL** and **Secret PIN**, and click **Save & Sync**.
