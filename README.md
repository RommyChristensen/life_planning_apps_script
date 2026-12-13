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
| Transactions | One row for each expense, income, saving or card payment you log in the app. **Account** is `Card` for credit card purchases, blank for BCA. **Limit month** (income rows only) is the month the income adds to, e.g. `2027-01`, or `none`. |
| Budget | One row for each month and category: `2026-11`, `Groceries`, `1.800.000` |
| Categories | Group, name, type (Income / Saving / Expense / Transfer), sort order, and on/off. Transfer is never counted as income, saving or spending. |
| Credit Card | Card settings in A1:B8 (you fill these in). Below them, the script writes what you owe, the available limit, and every bill with its status. Use **My Budget → Refresh credit card** after editing the tab by hand. |

You can also edit these tabs directly. Keep the Month cells as text in `yyyy-MM` format, and keep each category name exactly as it appears in **Categories**.

## Credit card
- **A card purchase** is logged like any expense, with **Paid with: Card**. It counts as spending on the day you buy, in its own category, and uses up the available limit.
- **Paying the bill** from BCA goes under **Card bill** (category *Credit Card Payment*, type Transfer). It isn't spending, so nothing is counted twice. It frees up the limit and pays the oldest unpaid statement first, so a bill paid in several parts works.
- **Which statement a purchase lands on:** purchases up to and including the statement day go on that statement. Later purchases go on the next one. Each statement is due on the due day.
- **Only purchases and payments from *Tracking starts* on count.** Whatever you owed that day goes in *Balance owed at start*. If you know how much of it is on a statement already, put that in *Of which already billed*; the rest lands on the next statement.
- The old *Credit Card Debt* category is kept, still counted as spending, for history from before tracking started. It's switched off, so it can't be picked for new entries.

## Monthly spending limit
- A month's limit is the income you entered as counting toward it. When you add income, choose **This month**, **Next month** or **Doesn't add** to limit (for refunds and transfers from savings). The choice is remembered, starting with Next month.
- The Plan screen compares planned savings plus expenses with the limit. Going over shows a warning but never blocks saving. Home shows the limit and the planned total.
- Income is still listed, and counted in Monthly View, on the day it was received. Only the limit follows the choice.
- Income rows with no Limit month count toward the month they were received in. A month with no income counted, from before the first month that has any, uses the planned income in the Budget tab.
