# RSVP tracker setup (Google Sheet)

When a guest taps **Reply on WhatsApp**, the invitation saves their name and number of guests as a new row in your Google Sheet, then opens WhatsApp as before. The sheet also shows the running total of guests.

Setup takes about 5 minutes and is free.

## 1. Make the sheet

1. Open https://sheets.new (signed in to your Google account) and name it, for example **Simant RSVPs**.
2. Go to **Extensions → Apps Script**.
3. Delete the code that is there, paste in the script below, and click **Save** (💾).

```js
// RSVP tracker for the Simant Sanskar invitation.
const SHEET_NAME = 'RSVPs';

// Run this once from the editor to create the RSVPs tab and give permission.
function setup() {
  getSheet_();
}

// The invitation page sends each RSVP here.
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const count = parseInt(data.guests, 10);
    const guests = Number.isFinite(count) ? Math.max(0, Math.min(30, count)) : 1; // 0 = not attending
    getSheet_().appendRow([new Date(), clean_(data.name), guests, clean_(data.lang)]);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// Opening the web app link in a browser shows this, so you can check it works.
function doGet() {
  return ContentService.createTextOutput('RSVP tracker is running.');
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange('A1:G1').setValues([[
      'Time', 'Name', 'Guests', 'Version', '', 'Total guests', '=SUM(C2:C)'
    ]]);
    sheet.getRange('A1:G1').setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(2, 240);
  }
  return sheet;
}

// Keeps names as plain text (a name starting with = is not run as a formula).
function clean_(value) {
  const text = String(value || '').trim().slice(0, 100);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}
```

4. In the function list at the top choose **setup**, then click **Run**. Google asks for permission: pick your account, then **Advanced → Go to (your project) → Allow**. It warns because you wrote the script yourself; that is expected.
   A new **RSVPs** tab appears in your sheet.

## 2. Publish it as a web app

1. Click **Deploy → New deployment**.
2. Click the gear ⚙️ next to "Select type" and choose **Web app**.
3. Set **Execute as: Me** and **Who has access: Anyone**. Click **Deploy**.
4. Copy the **Web app URL** (it ends in `/exec`). Opening it in a browser should say "RSVP tracker is running."

## 3. Connect the invitation

The invitation has three pages: `index.html` (Gujarati + English), `english.html` and `gujarati.html`. In **each of the three**, find the RSVP settings and paste the URL between the quotes:

```js
const RSVP_SHEET_URL = 'https://script.google.com/macros/s/.../exec';
```

While you are there, also put your WhatsApp number (country code + number, digits only) in `HOST_WHATSAPP_NUMBER`, so guests' replies come straight to you.

Commit and push. From then on every RSVP shows up in the sheet. The **Version** column shows which page the guest used (`both`, `en` or `gu`):

| Time | Name | Guests | Version |
|------|------|--------|---------|
| 12/20/2026 18:04 | Rajeshbhai & Family | 4 | gu |

**Total guests** at the top right adds up the Guests column.

## Good to know

- The sheet is private to you. Guests can only add rows; they cannot see it.
- If someone replies twice (for example, to change their count), both rows appear. Delete the older one.
- If you change the script later, publish the change with **Deploy → Manage deployments → ✏️ → Version: New version → Deploy**. The URL stays the same.
