# My Budget: setup

## 1. Add the code to your spreadsheet
1. Open the **Life Planning** spreadsheet.
2. Go to **Extensions → Apps Script**.
3. In `Code.gs`, delete what's there and paste in the contents of `Code.gs` from this folder.
4. Click **+ → HTML**, name the file `Index` (exactly, without `.html`), and paste in the contents of `Index.html`.
5. Click **Save** (💾).

## 2. Deploy it as a web app
1. Click **Deploy → New deployment**.
2. Click the gear icon ⚙ next to "Select type" and choose **Web app**.
3. Set **Execute as: Me** and **Who has access: Only myself**.
4. Click **Deploy**, then **Authorize access**. Google will say the app isn't verified. That's normal for your own script: click **Advanced → Go to (project name) → Allow**.
5. Copy the **Web app URL** (it ends in `/exec`).

## 3. Put it on your phone
Open the URL on your phone while signed in to the same Google account.
- **iPhone (Safari):** Share → *Add to Home Screen*
- **Android (Chrome):** ⋮ → *Add to Home screen*

## Updating the code later
After you change the code: **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy**. The URL stays the same.

## How the sheet is organised
| Tab | What it holds |
|---|---|
| Monthly View | Pick a month in B1 to see Planned vs Actual for every category. Rows over budget turn red. |
| Transactions | One row for each expense, income or saving you log in the app |
| Budget | One row for each month and category: `2026-11`, `Groceries`, `1.800.000` |
| Categories | Group, name, type (Income / Saving / Expense), sort order, and on/off |

You can also edit these tabs directly. Keep the Month cells as text in `yyyy-MM` format, and keep each category name exactly as it appears in **Categories**.
