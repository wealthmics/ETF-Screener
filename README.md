# MICS ETF Screener

Screens US listed ETFs and UCITS funds against their own peer groups. Built on the same ideas as the
MICS stock screener and linked to the deep analysis app.

- Screener: https://wealthmics.github.io/ETF-Screener/
- Fund pages: the `?view=etf` pages of the deep analysis app (repo `mics-deep-analysis`)

## Set up, once

1. Create the public repo `wealthmics/ETF-Screener` and upload everything in this folder to its root.
2. Settings, Pages: Deploy from a branch, `main`, `/ (root)`.
3. Settings, Actions, General, Workflow permissions: Read and write.
4. Actions tab: run **Build ETF screener**.

If you use another repo name, change `ETF_BASE` in `app.py` of the deep analysis repo to match.

## Update the data

Export the ETF list from TradingView and upload the CSV to `data/`. Any file name works, but keep the date in it:
the newest date wins. The build starts by itself. Delete old exports now and then, because each is about 16 MB.
Superinvestor holdings come from the Stock-Screener repo each night.

## Files

| File | What it does |
| --- | --- |
| `etf_screener.py` | Reads the export, groups and scores the funds, writes everything below |
| `template.html` | The screener page |
| `index.html`, `data.js` | The published screener |
| `etfs.json` | The feed the deep analysis app reads |
| `output/MICS_ETF_Screener.xlsx` | Every rated fund, the peer groups and the method |

Weights, cut-offs and the output folder are settings at the top of `etf_screener.py`. The method is on the page itself,
under "How the ratings work".

## What is covered

US listed ETFs and UCITS funds. Exchange traded notes and commodities (ETNs, ETCs) and funds that invest only in India
are left out. To bring India back, empty `LEAVE_OUT_PLACES` at the top of `etf_screener.py`.

## Same page as the stock screener

`template.html` is the stock screener's page with ETF rules: asset classes stand where it has sectors and peer groups
where it has industries. The side bar, sliders, table, Excel sheets and slides work the same way. The rules, floors and
which ones start ticked are `RULES`, `FLOORS` and `START_ON` in `etf_screener.py`.
