# FIF 2027 Voting – Setup Guide (about 10 minutes)

**How it works:** the voting page sends each vote to a Google Apps Script, which adds a row to a Google Sheet.
The sheet has a **Votes** tab (every vote) and a **Results** tab (live counts, % share, rank, and a chart).
To get an Excel file at any time, open the sheet and go to **File → Download → Microsoft Excel (.xlsx)**.

Files:
| File | Purpose |
|---|---|
| `Code.gs` | Backend: saves votes, blocks duplicate mobile numbers, builds the Results sheet |
| `index.html` | The voting page (official, responsive) |
| `worker.js` | Same page, packaged for your Cloudflare Worker (`*.workers.dev`) |

---

## Step 1 – Create the Google Sheet + backend
1. Using the school Google account, go to **sheets.google.com** and create a blank sheet named **FIF 2027 Voting**.
2. Open **Extensions → Apps Script**.
3. Delete the sample code, paste all of `Code.gs`, and click **Save**.
4. In the function dropdown, choose **setup** and click **Run**. Allow the permissions when asked
   (Advanced → Go to project → Allow).
   This creates the **Votes** and **Results** tabs.

## Step 2 – Publish the backend
1. Click **Deploy → New deployment**, then the gear icon → **Web app**.
2. Set **Execute as: Me** and **Who has access: Anyone**.
3. Click **Deploy** and copy the **Web app URL** (it ends with `/exec`).

## Step 3 – Connect the page
In `index.html` (or `worker.js`), find this line and paste your URL:
```js
const SCRIPT_URL = "PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE";
```

## Step 4 – Host the page
**Option A: Cloudflare Workers (what you use now)**
Cloudflare dashboard → Workers & Pages → your worker (`patient-sound-005c`) → **Edit code** → replace everything with
`worker.js` (after Step 3) → **Deploy**.

**Option B:** Upload `index.html` to any web hosting, Netlify Drop, Cloudflare Pages, or GitHub Pages.

## Step 5 – Test
Cast 2–3 test votes, check that rows appear in **Votes**, then delete those rows before the event.
Try the same mobile number twice. The second vote should be blocked.

---

## Using it at the event
- **Visitors' phones (QR code):** share the normal link. Each phone also remembers that it has voted.
- **Shared kiosk tablet or laptop:** open the link with `?kiosk=1` at the end, e.g.
  `https://patient-sound-005c.rgmisoffice.workers.dev/?kiosk=1`.
  After each vote, the form resets for the next person after 8 seconds.

## Settings (top of `Code.gs`)
- `ENFORCE_VOTING_WINDOW: true` allows votes only from 6 Jan 2027, 8:00 AM to 8 Jan 2027, 8:00 PM IST.
  Turn this on after testing.
- `ONE_VOTE_PER_MOBILE: false` turns off the duplicate check.
- If you change department names, change them in **both** `Code.gs` and the page, then run `setup()` again.

> **Important:** after any change to `Code.gs`, go to **Deploy → Manage deployments → Edit (pencil) →
> Version: New version → Deploy**. The URL stays the same.

## Good practice
- Keep the sheet shared only with staff who need it, because it holds visitors' mobile numbers.
- Delete the mobile number column after the results are announced.
