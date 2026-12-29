# ReceiptTracker
## Google Apps Script trackers for receipts and cash, called from Apple Shortcuts

This repo holds three separate trackers. Each one needs its own Google Sheet and its own Apps Script project.

| Tracker | Files to paste into its Apps Script project |
|---|---|
| Hair receipts | `receipts/ReceiptTrackingAutomation.js` + `receipts/hair/Config.js` |
| Horse receipts | `receipts/ReceiptTrackingAutomation.js` + `receipts/horse/Config.js` |
| Cash drawer | `cash-drawer/CashTracker.js` |

The two receipt trackers share the same script. Only the config differs (categories, aliases, users, Drive folder), so a fix to the script has to be pasted into both projects.

## Receipt trackers

Saves each receipt to a transaction log in Google Sheets, adds it to the monthly expense table, and saves photos to the configured Drive folder.

### Setup
1. Create a Google Sheet, then open Extensions → Apps Script.
2. Add the two files from the table above.
3. In the Apps Script editor, set the real values for `API_KEY_USERS` and `RECEIPTS_FOLDER_ID`. This repo is public, so don't commit them.
4. Check the time zone under Project Settings.
5. Reload the sheet and run Receipt Tracking → Initialize Spreadsheet.
6. Deploy → New deployment → Web app. Execute as yourself, with access set to Anyone.
7. Put the web app URL and an API key in the Apple Shortcut.

After changing the script, publish it with Deploy → Manage deployments → Edit → New version. The URL stays the same.

### Request
POST to the web app URL with JSON:

| Field | Value |
|---|---|
| `apiKey` | text |
| `date` | yyyy-mm-dd |
| `category` | text: a category or alias from `Config.js`. Anything else is added as a new category |
| `amount` | text (`$`, commas and spaces are removed) |
| `photosBase64` | optional list of photos converted to base64 |
| `photoBase64` | optional single photo converted to base64 |

## Cash drawer

Tracks bill counts and warns when a denomination runs low. Set the keys in `API_KEY_USERS` at the top of the script, run Cash Drawer → Setup Sheets once, then deploy it as a web app as described above.

- GET with `?apiKey=...` returns the drawer status.
- POST with `apiKey`, `action` (`delta` or `set`), `bills` (for example `{"20": 2, "5": -3}`) and an optional `note` updates the counts.
