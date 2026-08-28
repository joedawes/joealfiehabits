# Habit Tracker v6

v6 adds automatic month creation.

## GitHub Pages
Upload/replace all website files as usual. `Code.gs` does not need to be in GitHub; it is included here only as the Apps Script source.

## Google Apps Script — required for v6
1. Open the Apps Script project already connected to the habit tracker.
2. Replace the contents of `Code.gs` with the new `Code.gs` from this folder.
3. Click **Deploy → Manage deployments**.
4. Edit the existing Web App deployment (pencil icon).
5. Choose **New version**, then **Deploy**.
6. Keep **Execute as: Me** and **Who has access: Anyone**.

You should be able to keep the same `/exec` URL, so `index.html` normally needs no API URL change.

## Automatic month rule
- Before the 25th: no future sheet is created.
- From the 25th onward: opening the app checks Joe and Alfie and creates next month if it is missing.
- It duplicates the most recent sheet for each person, keeps habit names/formatting, generates the correct dates, and clears habit scores.
- If the next-month sheet already exists, it does nothing.
- It also has a rollover safety net: if the current month is missing after the calendar turns, it creates it from the most recent prior sheet.
