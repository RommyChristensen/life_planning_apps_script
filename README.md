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

## 3. Put it on your phone, with its own icon
Apps Script pages can't set a home-screen icon, so the `docs/` folder holds a small launcher page that has the icon and opens the app.

1. In this repo on GitHub, open `docs/index.html`, click ✏️, replace `PASTE_YOUR_EXEC_URL_HERE` with your `/exec` URL, and commit.
2. Go to **Settings → Pages**. Under *Build and deployment*, choose **Deploy from a branch**, then branch **main** and folder **/docs**, and click **Save**.
3. After a minute, open `https://rommychristensen.github.io/life_planning_apps_script/` on your phone. The page shows the steps for adding it to your home screen:
   - **iPhone (Safari):** Share → *Add to Home Screen*
   - **Android (Chrome):** ⋮ → *Add to Home screen* / *Install app*

Opened from that icon, the launcher goes straight to the app. Opened in a normal browser tab, it shows the setup steps and an **Open My Budget** button. The `/exec` URL in the launcher is public, but only your Google account can open the app (it's deployed as "Only myself").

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
