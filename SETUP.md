# Habit Tracker V1 — setup

## 1. Google Sheet
You can leave the workbook basically as it is.

Recommended rename:
- `Joe September 26` → `Joe - September 26`

The API accepts both formats, so this is optional.

## 2. Apps Script
1. Open the Google Sheet.
2. Extensions → Apps Script.
3. Delete the starter code.
4. Paste all of `Code.gs`.
5. Save.
6. Deploy → New deployment → Web app.
7. Execute as: **Me**.
8. Who has access: **Anyone**.
9. Deploy and approve permissions.
10. Copy the Web App URL ending in `/exec`.

## 3. Website
Open `index.html` and replace:

`PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE`

with the `/exec` URL from step 2.

## 4. GitHub Pages
Upload these files to a GitHub repository:
- index.html
- manifest.webmanifest
- sw.js
- icon.svg

GitHub repo → Settings → Pages → Deploy from branch → `main` / root.

Open the Pages URL on iPhone.

## 5. iPhone app-style install
Safari → Share → Add to Home Screen.

## Current data rules
- blank = not decided / not yet completed
- `1` = done
- `0.5` = partial
- `0` = missed

V1 does NOT automatically turn old blanks into zero yet. Add that after the basic sync is proven stable.
