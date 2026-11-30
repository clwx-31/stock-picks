# Stock picks website

This repository owns https://clwx-31.github.io/stock-picks/. It is a separate
project from `../stock-weekly-tracker` (the earlier portfolio). "Update the
stocks" means this repository.

## Files

| File | Role |
|---|---|
| `portfolio.csv` | The original purchase on Oct 26, 2026: symbol, company, sector, shares, buy price. Source for the Picks tab and the Word write-up. |
| `history.csv` | The saved record of every week's prices, one row per stock held per update. Append only. |
| `sales.csv` | Every sale: date, symbol, shares, price, quote_time, fee_per_share. Append only. Source for the Sell tab. |
| `build.js` | Generates `index.html` (Picks), `weekly.html` (Weekly), `sell.html` (Sell) and `Weekly-Archive.docx`, and checks the math. Never hand-edit those outputs. |
| `Weekly-Archive.docx` | Every week that has rolled off the Weekly tab, newest first. Created by the second update. |
| `tools/build_doc.js` | Rebuilds `Stock-Picks-Data-Centers.docx` from `portfolio.csv`. |

Run `npm install` once if `node_modules/` is missing; `build.js` needs it.

## How the Weekly tab works

- It shows exactly two prices per stock: last week's and this week's, each
  with its total (price × shares), then two Difference columns: per share =
  this week's price − last week's price, and total = this week's total − last
  week's total (per share × shares). The total row sums the totals only.
- Profit/loss started at $0.00 on Oct 26, 2026. Each update adds that week's
  total difference to last week's profit/loss, and the result is carried to the
  next week. Unspent budget (the rest of the $20,000–$25,000) is never counted.
- After a sale, the next week starts from the Sell tab's new balance instead
  (see Sales below).
- When a new week arrives, the week that drops off the page goes into
  `Weekly-Archive.docx`, which the Weekly tab links to. Older weeks are kept
  for reference only; they do not change the profit/loss.

## When the user says "update the stocks"

Update only the Weekly tab. The Picks tab, `portfolio.csv` and the Word
write-up record the original purchase and do not change.

1. Check the actual current date and time in ET. The latest date in
   `history.csv` is last week.
2. Fetch live quotes for every symbol still held (`node build.js` prints them
   as `next update: N symbols`; sold-out stocks are left out) the moment the user
   asks, in parallel so the times are close together:
   `https://api.stockanalysis.com/api/quotes/s/<symbol in lowercase>`.
   Use `p` as the price, rounded half up to the cent (173.525 → 173.53), and
   the time from `u` (for example `11:33 AM EST`). Do not use closing prices or
   the cached stockanalysis.com HTML pages. If the market is closed, the quote
   is the last trade; say so in the report.
3. Append one row per held symbol to `history.csv` as
   `date,symbol,shares,price,quote_time`, dated today (`YYYY-MM-DD`), with shares
   carried forward from last week minus any sold after last week's update.
   Never edit or delete earlier rows. If today already has rows, ask before
   replacing them.
4. Run `node build.js`. It moves this week's prices into next week's "Last
   week" columns automatically, computes each Difference, carries the
   profit/loss forward and archives the week that rolled off. It stops if a
   price is missing, a sold-out stock is still listed, dates are out of order,
   shares changed, or the profit/loss does not reconcile.
5. Recheck independently in integer cents: each row's totals, per-share
   difference and total difference, the column totals, and last week's profit/loss + this week's difference =
   this week's profit/loss.
6. `git diff --stat` must show only `history.csv`, `weekly.html` and
   `Weekly-Archive.docx` (the archive appears from the second update on). Run
   `git diff --check`.
7. Commit as `Update stocks for <Mon D, YYYY>`, push to `origin main`, wait for
   the Pages build, and confirm the live `weekly.html` matches the local file.
8. Report the date and quote-time range, this week's total difference (gain or
   loss, and how much), the new profit/loss, and the biggest gain and loss.

## Sales

A sale happens right after that day's weekly update, at that update's prices.
Commit it separately from the update.

1. Append one row per stock to `sales.csv`:
   `date,symbol,shares,price,quote_time,fee_per_share`. The date, price and
   quote_time must match that day's `history.csv` row; the fee is $3.00 per
   share unless the user says otherwise.
2. Run `node build.js`. The Sell tab shows the latest sale day: company,
   symbol, price per share, shares sold, total sale (price × shares), the
   amount added to the balance (total sale − fee × shares), and the new
   balance. The balance starts at that day's profit/loss, as the user decided
   on Nov 30, 2026.
3. The next weekly update carries that new balance forward and leaves out
   stocks with no shares left. `build.js` stops if a sold-out stock is still
   listed or a partly sold stock's shares do not match.

Buying shares is not supported yet. Ask how to record a purchase first; money
spent on new shares must not show up as a gain.

## Style

Black and white, minimal, with no colors added. Gains and losses are shown with
`+` and `−` signs. Keep both tabs working at phone width.
