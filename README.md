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

Opened from that icon, the launcher shows the app inside itself, full screen, with no browser bar. For that, `doGet` allows framing (`ALLOWALL`) and the app tells the launcher when it has loaded. If the app can't load inside the launcher within about 9 seconds (for example Google sign-in is blocked in a frame on some iPhones), the launcher falls back to opening it directly, which shows the browser bar, and remembers that for a day. Opening the launcher page in a normal browser tab resets that. The icon is the coin hero on a red comic background; to get a new icon, remove the old home-screen shortcut and add it again. (Older behaviour: the launcher went straight to the app.) Opened in a normal browser tab, it shows the setup steps and an **Open My Budget** button. The `/exec` URL in the launcher is public, but only your Google account can open the app (it's deployed as "Only myself").

## Updating the code later
After you change the code: **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy**. The URL stays the same.

## How the sheet is organised
| Tab | What it holds |
|---|---|
| Monthly View | Pick a month in B1 to see Planned vs Actual for every category. Rows over budget turn red. |
| Transactions | One row for each expense, income, saving or card payment you log in the app. **Account** is `Card` for credit card purchases, blank for BCA. **Limit month** (income rows only) is the month the income adds to, e.g. `2027-01`, or `none`. **Pocket** and **Ref** (columns J and K) are filled for pocket moves; Ref is the BCA reference number. |
| Budget | One row for each month and category: `2026-11`, `Groceries`, `1.800.000` |
| Categories | Group, name, type (Income / Saving / Expense / Transfer), sort order, on/off, and optional **Behavior** (Fixed / Variable / One-off, column F). Transfer is never counted as income, saving or spending. |
| Forecast | Settings in A1:B4 for the Report screen: *Main account balance*, *Balance as of*, *Salary day*. The app writes the balance and time when you press Save; you can set the salary day (default 28) there or in the app. |
| Pockets | One row per BCA pocket (see below). The script writes each pocket's balance into **Balance now**. |
| Credit Card | Card settings in A1:B8 (you fill these in). Below them, the script writes what you owe, the available limit, and every bill with its status. Use **My Budget → Refresh credit card** after editing the tab by hand. |

You can also edit these tabs directly. Keep the Month cells as text in `yyyy-MM` format, and keep each category name exactly as it appears in **Categories**.

## Credit card
- **A card purchase** is logged like any expense, with **Paid with: Card**. It counts as spending on the day you buy, in its own category, and uses up the available limit.
- **Paying the bill** from BCA goes under **Transfer**, category *Credit Card Payment* (type Transfer). It isn't spending, so nothing is counted twice. It frees up the limit and pays the oldest unpaid statement first, so a bill paid in several parts works.
- **Which statement a purchase lands on:** purchases up to and including the statement day go on that statement. Later purchases go on the next one. Each statement is due on the due day.
- **Only purchases and payments from *Tracking starts* on count.** Whatever you owed that day goes in *Balance owed at start*. If you know how much of it is on a statement already, put that in *Of which already billed*; the rest lands on the next statement.
- The old *Credit Card Debt* category is kept, still counted as spending, for history from before tracking started. It's switched off, so it can't be picked for new entries.

## Monthly spending limit
- A month's limit is the income you entered as counting toward it. When you add income, choose **This month**, **Next month** or **Doesn't add** to limit (for refunds and transfers from savings). The choice is remembered, starting with Next month.
- The Plan screen compares planned savings plus expenses with the limit. Going over shows a warning but never blocks saving. Home shows the limit and the planned total.
- Income is still listed, and counted in Monthly View, on the day it was received. Only the limit follows the choice.
- Income rows with no Limit month count toward the month they were received in. A month with no income counted, from before the first month that has any, uses the planned income in the Budget tab.

## BCA pockets
Pockets are kept in the **Pockets** tab, one row each: *Pocket* (name as in BCA), *Account* (A or B, just a label), *Kind* (`Saving` or `Spending`), *Categories* (comma separated, e.g. `Electricity, Internet`), *Opening balance*, *Starts on* (e.g. 2027-01-01), *Active*. If the tab is missing, the pocket screens stay hidden.

- **Balance** = opening balance + money in − money out, counting only rows dated on or after *Starts on*. Whole rupiah.
- **Saving into a pocket:** log a Saving (for example *Marriage Saving*) and pick the pocket. It counts as savings toward the month. The pocket is optional, so old savings entries still work.
- **Moving money into a spending pocket** is a Transfer called *Pocket Top-up*. It isn't spending and doesn't touch the limit.
- **Taking money out of a pocket to the main account** is a Transfer called *Pocket Withdrawal*. It isn't income. The spending is counted when you pay from the main account. The Pockets screen lists every withdrawal, with filters for pocket and month.
- **Match BCA balance** (per pocket on the Pockets screen) adds a *Pocket Adjustment* for the difference between the app and BCA (interest, rounding). It isn't spending; you can delete it from History.
- A pocket below zero shows a warning, but saving is never blocked.
- Categories needed: *Pocket Top-up*, *Pocket Withdrawal*, *Pocket Adjustment* (all type Transfer), plus one Saving category per savings pocket.

**Importing BCA emails.** The app doesn't read your email. Ask Claude to import the "Tambah Dana Poket" (into a pocket) and "Pindahkan Poket" (pocket to main account) mails. Each row keeps its BCA reference number in **Ref**, so running it again never adds the same mail twice, and mails dated before a pocket's start are skipped.

## Report and forecast
Open **Report** from the card on Home.

**Everyday spending averages** (per day, per week, per month, and by category) use only *Variable* categories, over the last 4 weeks, 8 weeks or all history, up to yesterday. Behavior comes from column F of Categories, or from a default when it's blank: bills (Internet, Electricity, IPL, Vehicle Payments, Claude, Youtube, Mama, subscriptions) are *Fixed*; Apartment, gifts and similar are *One-off*; everything else is *Variable*. You can change it when you edit a category. A single item of Rp 500.000 or more that is at least 8 times the usual amount in its category (like an insurance payment filed under Other / Misc) is also shown as one-off. Income, savings, transfers, pocket moves, card payments and the old *Credit Card Debt* rows are never counted. Card purchases count on the day you buy.

**Forecast to salary** needs a tab named **Forecast**:

| A | B |
|---|---|
| Setting | Value |
| Main account balance | (filled by the app) |
| Balance as of | (filled by the app) |
| Salary day | 28 |

Type the balance you see in BCA with **Update balance**. The forecast starts from it, plus cash moves you log afterwards (income in; spending, savings, card payments and pocket top-ups out; pocket withdrawals in; card purchases don't move cash until the bill is paid). From there it subtracts the card bills due before salary, the unpaid *Fixed* lines of this month's budget (untick any you know fall after salary; planned savings are listed but off by default), and everyday spending for the days left at your average. *Busy case* adds a heavier-than-usual stretch. With only a few weeks of history this is a rough guide, and the screen says so.

## Comic game mode: XP, streaks, missions and badges

The whole app has a comic-book look and a small game on top. Nothing new is needed in the sheet: the game is worked out from your Transactions, Budget, Pockets and Credit Card tabs every time the app loads, so it can't be faked.

- **Home**: your level and XP bar, the day streak, and this month's budget as a "boss" (its health is the budget left). Today's missions sit under it. **Plan** and **Categories** are in the Toolbox at the bottom of Home.
- **Quests**: the 7-day streak calendar, a "nothing spent today" check-in (keeps the streak alive without a made-up transaction), the weekly missions and how XP works.
- **Badges**: 12 badges in three groups (Logging, Saving, Control). Locked ones show progress or a hint.
- **XP**: +10 per day you log something (+5 if logged the same day), +5 for a check-in, +10 when everyday spending stays under that day's allowance, savings XP (capped per day), +100 when a month ends at or under budget, +50 per card bill paid in full, plus weekly mission bonuses. Spending never earns XP and nothing takes XP away. Level n to n+1 costs 200 + 100 x (n - 1) XP.
- **Everyday allowance**: the month's planned Variable expenses divided by the days in the month (see Behavior in Categories).
- **Pop-ups, sound and buzz**: new badges and level-ups show a full-screen pop-up once. Saving plays a stamp animation and a short sound. The Toolbox has a Sound switch (it also turns off the phone buzz). Android phones can vibrate; iPhone Safari blocks it. With "reduce motion" on in the phone, animations stay still.
- **What is stored**: only three small things, in the script's Script properties (not in the sheet): check-in days, the days a BCA balance was matched or saved, and which badges have already popped up. Delete the `game_v1` property to reset the pop-ups.

Imported rows that carry a BCA reference (column K) don't count as logging, so importing emails can't farm the streak.
