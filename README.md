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
3. Open Project Settings → Script Properties and add the properties below. This repo is public, so keep the real values there and never in the code.
4. Check the time zone under Project Settings.
5. Share the Receipts folder in Drive with everyone who needs to open receipts. Photos have the same access as the folder, and people must be signed in to Google.
6. Reload the sheet and run Receipt Tracking → Initialize Spreadsheet.
7. Deploy → New deployment → Web app. Execute as yourself, with access set to Anyone.
8. Put the web app URL and an API key in the Apple Shortcut.

| Script Property | Value |
|---|---|
| `API_KEY_USERS` | JSON of key to user name, for example `{"a-long-random-key": "Levi", "another-long-key": "Kate"}` |
| `RECEIPTS_FOLDER_ID` | The ID at the end of the Drive folder's URL. If unset, the first photo creates a Receipts folder and saves its ID here |
| `MONTH_FOLDER_IDS` | Written by the script to find folders faster. Don't add or edit it |

After changing the script, publish it with Deploy → Manage deployments → Edit → New version. The URL stays the same.

### Totals
The monthly table uses formulas that add up the transaction log and the manual entries log, so adding, editing or deleting a row in either log updates it. If you change a receipt's date to another month, change its Month column too.

A red warning appears under the table when the logs hold money the table doesn't count, such as an entry with a misspelled category.

Year sheets created by older versions of the script hold stored numbers instead. They keep working as before. To convert one, open it and run Receipt Tracking → Switch Totals to Formulas. It lists any totals that don't match the logs and lets you keep them.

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

For faster uploads, add a Resize Image step (about 1,500 px wide) to the Shortcut before the photos are converted to base64.

## Cash drawer

Tracks bill counts and warns when a denomination runs low. Add an `API_KEY_USERS` Script Property as described above, run Cash Drawer → Setup Sheets once, then deploy it as a web app as described above.

- GET with `?apiKey=...` returns the drawer status.
- POST with `apiKey`, `action` (`delta` or `set`), `bills` (for example `{"20": 2, "5": -3}`) and an optional `note` updates the counts.
