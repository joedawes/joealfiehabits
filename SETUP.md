# Habit Tracker v9

v9 adds smart mid-month habit changes and automatic finalization of past days.

## What changed
- A habit added mid-month only exists from the day it is first detected.
- If a habit name/goal changes mid-month, earlier dates keep the old name and the new version begins on the change date.
- Once a day has passed, any remaining blank cells for habits that were active that day are automatically written as `0`.
- The Aug 27–31 soft trial remains protected and is never auto-zeroed.
- Automatic next-month creation from v6/v7 remains in place.

The script creates a hidden sheet named `_HabitTrackerMeta`. Do not delete it; it stores the effective dates for habit additions/name changes.

## GitHub Pages
Upload/replace the website files as usual. The footer should read `Habit Tracker · v9`.

## Google Apps Script — required
1. Open the existing Apps Script project.
2. Replace all of `Code.gs` with the new `Code.gs` from this folder.
3. Go to **Deploy → Manage deployments**.
4. Edit the existing Web App deployment.
5. Choose **New version**, then **Deploy**.
6. Keep **Execute as: Me** and **Who has access: Anyone**.

The existing `/exec` URL should remain the same.

## Important timing detail
The change date is the first day the v9 script *sees* the new/renamed habit. So after editing a habit name in Google Sheets, open/refresh the habit app that day. Normally that is automatic because the app is what you use to track the habits.
