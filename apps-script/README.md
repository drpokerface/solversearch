# Waitlist referral setup (Google Sheets + Apps Script)

The waitlist form on `waitlist.html` sends signups to a Google Apps Script web app,
which writes them to the waitlist Google Sheet. `Code.gs` in this folder is the
updated script that adds referral links. It lives in Google, not on GitHub Pages,
so it has to be pasted in by hand. Do these steps **before** merging the site change.

## 1. Add three columns to the sheet

In row 1 of the waitlist tab, add these headers next to the existing ones
(Name, Email, Phone, Occupation, and any timestamp column). Spelling must match exactly:

| Header | What goes in it |
| --- | --- |
| `Referral Code` | The person's own 6-character code, filled in by the script |
| `Referred By` | The code of whoever referred them, blank if nobody did |
| `Referral Count` | How many people signed up with their code |

The script fills `Referral Count` for each new row with a formula like this
(here `F` is the Referral Code column and `G` is Referred By; the script works out
the real letters for you):

```
=IF(F2="","",COUNTIF(G:G,F2))
```

If you'd rather fill it yourself, put that formula in the first data row of
`Referral Count`, change the letters to match your columns, and drag it down.

## 2. Replace the script

1. Open the waitlist sheet, then **Extensions > Apps Script**.
2. Replace everything in `Code.gs` with the contents of `apps-script/Code.gs` from this repo.
3. If the waitlist isn't the first tab, set `SHEET_NAME` at the top to the tab's name.
4. Save.
5. Optional: run `backfillReferralCodes` once (pick it in the function menu and press **Run**)
   to give a code to everyone who joined before this change. Google will ask you to
   authorize the script the first time.

## 3. Redeploy the web app

1. **Deploy > Manage deployments**, select the existing web app deployment, press the
   pencil (edit) icon, set **Version** to **New version**, and press **Deploy**.
   Keep **Execute as: Me** and **Who has access: Anyone**.
2. Editing the existing deployment keeps the same web app URL. If you create a
   **new** deployment instead, Google gives you a new URL: copy it into
   `SCRIPT_URL` near the bottom of `waitlist.html`.
3. To check it's live, open the web app URL in a browser. It should show
   `{"result":"ok", ...}`.

## How it works

- Visiting `https://solversearch.com/?ref=CODE` (or `waitlist.html?ref=CODE`) saves the
  code in the browser, so it's still there if the visitor looks around first.
- On signup the site sends it as `Referred By`. The script keeps it only if it matches
  an existing code, so a typo or made-up code is simply left blank.
- The script makes a new unique code, saves the row, and returns the code. The site then
  shows the person their link, `https://solversearch.com/?ref=CODE`, with a Copy button.
- If the email is already on the list, no second row is added and the person gets
  their existing code back.
