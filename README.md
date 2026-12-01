# Portfolio Tracker

Turn your Interactive Brokers (IBKR) account into an Excel workbook with your trades, prices, exposures and risk figures.

- **For:** an IBKR account holder who wants to track a portfolio in Excel.
- **Last updated:** 1 December 2026.

## Overview

The tracker reads your IBKR account in read-only mode and never places orders. Run one script, `./update_portfolio.sh`, and it does five things:

1. It copies new trades into the workbook.
2. It fetches daily prices.
3. It looks up sector, region and currency data.
4. It recalculates the analytics.
5. It checks the workbook against your IBKR account.

The result is `output/portfolio_workbook.xlsx`.

You need Python 3.11 or later, `uv`, and IBKR Gateway or Trader Workstation (TWS) running with the API turned on.

## Contents

- [Overview](#overview)
- [Check the requirements](#check-the-requirements)
- [Install the project](#install-the-project)
- [Run an update](#run-an-update)
- [Configure the tracker](#configure-the-tracker)
- [Fill in your own targets and limits](#fill-in-your-own-targets-and-limits)
- [Find your way around the workbook](#find-your-way-around-the-workbook)
- [Good to know](#good-to-know)

## Check the requirements

| Requirement | Why |
|---|---|
| macOS or Linux with `bash` | `update_portfolio.sh` is a bash script. |
| Python 3.11 or later | Set in `pyproject.toml`. |
| [`uv`, the Python package manager](https://docs.astral.sh/uv/) | Installs the exact versions in `uv.lock`. |
| IBKR Gateway or TWS, running and logged in | The scripts connect to it for trades, positions, cash and prices. |
| The IBKR API turned on, on the port in `config/portfolio.yaml` | The default port is 4001, the usual port for a live IBKR Gateway. |
| Internet access | Prices, names and fundamentals come from Yahoo Finance. Fund holdings come from iShares. |
| Excel, or another program that calculates formulas | The scripts write formulas. They only show values once a spreadsheet program opens the file. |

The Python packages are `ib_insync`, `openpyxl`, `pandas`, `pyyaml` and `yfinance`. `uv` installs them for you.

## Install the project

1. Clone the repository and open its folder.
2. Install the packages:

   ```bash
   uv sync
   ```

   This creates the `.venv` folder that `update_portfolio.sh` needs. If you use `pip` instead, create the virtual environment at `./.venv`.
3. Open `config/portfolio.yaml` and set the IBKR `host`, `port` and `client_id` to match your Gateway or TWS.

## Run an update

1. Start IBKR Gateway or TWS and log in.
2. Close the workbook in Excel. The scripts cannot save while Excel holds the file open.
3. From the repository root, run:

   ```bash
   ./update_portfolio.sh
   ```

4. Open `output/portfolio_workbook.xlsx`.

The script runs these steps in order and stops at the first one that fails:

1. `build_workbook.py` creates an empty workbook. It runs only when no workbook exists yet.
2. `sync_ibkr_trades.py` adds new IBKR trades to `Trade_Log`.
3. `refresh_market_data.py` fetches daily prices from IBKR. If IBKR has no prices for a ticker, it uses Yahoo Finance.
4. `refresh_reference_data.py` fetches names, sectors, regions, currencies and fundamentals. It uses Yahoo Finance first and IBKR for missing names. It also uses fund holdings from iShares.
5. `rebuild_analytics.py` recalculates every analytics sheet and the dashboard.
6. `reconcile.py` compares the workbook's positions and cash with your IBKR account.

Each step writes a log to `logs/`, named with the date, time and step. When a step fails, the script prints the last 50 lines of its log.

You can run a single step yourself, for example `.venv/bin/python scripts/rebuild_analytics.py`. Run it from the repository root, because the scripts find `config/portfolio.yaml` and the workbook by paths relative to it.

> **Warning:** Do not run `scripts/build_workbook.py` on its own while a workbook exists. It replaces the file without asking. You would lose your trade log, settings, targets and exit limits.

## Configure the tracker

Settings live in two places: the configuration file and the `Settings` sheet in the workbook.

### The configuration file

These keys in `config/portfolio.yaml` are the ones the scripts read:

| Key | What it sets |
|---|---|
| `ib.host`, `ib.port`, `ib.client_id` | Where to reach IBKR Gateway or TWS. |
| `paths.workbook_output` | Where to save the workbook. |
| `instruments` | How to split each fund by sector and region. See the next list. |
| `yfinance_fallback` | Optional. Turns the Yahoo Finance price fallback on or off, in general (`enabled`, `default`) or per ticker (`tickers`). It is on by default. |

The keys `portfolio.start_date`, `portfolio.base_ccy` and `ib.readonly` are not read. The scripts always connect in read-only mode. Set the start date and base currency in the `Settings` sheet instead.

For each ticker under `instruments`, the tracker takes sector and region data from the first source that exists:

1. `sectors` and `regions`: weights you type in yourself. Each set should add up to 1.
2. `holdings_url`: an iShares holdings file in CSV format, which gives the sector and country of every holding in the fund.
3. Yahoo Finance, under the symbol in `yahoo`. IBKR symbols often differ from Yahoo symbols.

If a holdings link stops working, that fund appears as "Unclassified".

### The Settings sheet

| Parameter | Default | What it sets |
|---|---|---|
| Start Capital | 100000 | The cash you started with. Cash balances count from this amount. |
| Start Date | 2024-01-01 | The date the dashboard shows. When the trade log is empty, existing positions get this date. |
| Risk Free Rate | 0.02 | The yearly rate used for the Sharpe and Sortino ratios. |
| Base Currency | USD | The currency all values are shown in. |
| Benchmark | URTH | The ticker your returns are compared with. |

## Fill in your own targets and limits

Most sheets are rebuilt on every run. These cells are yours, and they keep their values across rebuilds:

- **Settings sheet:** every value in column B.
- **Rebalancing sheet:** `Target_Weight` for each ticker, for example 25%. The targets should add up to 100%. The drift chart appears once at least one target is filled in. A positive `Trade_Value` means buy.
- **Exit_Monitor sheet:** the yellow `Limit` cells. Fill a limit to turn its rule on. The price-stop rule is on even without a limit. The sheet then suggests an action for each stock:

| Rules that fire | Suggested action |
|---|---|
| The price stop, or 2 or more "thesis wrong" rules | Sell all |
| A "played out" rule | Trim 1/2 |
| 1 "thesis wrong" rule | Trim 1/3 |
| None | Hold |

## Find your way around the workbook

Only some sheets are meant for reading. The others hold source data or intermediate results that the readable sheets are calculated from.

### Read these sheets

| Sheet | What it tells you |
|---|---|
| Dashboard | Start here. Key figures (return, risk ratios, drawdown, costs, benchmark comparison), charts and a monthly returns heatmap. |
| Positions | What you hold now, with value, weight and profit or loss. |
| Sector_Exposure, Geographic_Exposure, Currency_Exposure | How the portfolio splits by sector, region and currency, looking through funds to their holdings. |
| Contribution | How much each position added to the total return. |
| Rebalancing | How far each position is from its target weight, and the trade that closes the gap. You also type targets here. |
| Exit_Monitor | Whether a sell rule has fired for a single stock, and the suggested action. You also type limits here. |
| Reconciliation | Whether the workbook still matches your IBKR account. Check it when the figures look wrong. |

### Edit this sheet

| Sheet | What it is for |
|---|---|
| Settings | Your parameters. See [The Settings sheet](#the-settings-sheet). |

### Leave these sheets alone

The scripts fill these sheets. The readable sheets are calculated from them. `rebuild_analytics.py` hides them on every run. To see one, right-click any sheet tab in Excel and choose **Unhide**.

| Sheet | What it holds | What uses it |
|---|---|---|
| Trade_Log | Every trade, synced from IBKR. This is the source of all holdings and cash. Add trades by hand only when IBKR no longer returns them. | Daily_Units, Daily_Cash, Positions |
| Market_Data | Daily prices for every ticker. | Daily values and Positions |
| Daily_Units, Daily_Cash | Units held and cash for each day. | Equity_Curve |
| Equity_Curve | Daily portfolio value and returns, next to the benchmark. | Dashboard figures and charts |
| Reference_Data | Names, sectors, regions and currencies. | Positions |
| Reference_Exposure | Each fund's weights by sector, region and currency. | The three exposure sheets |
| Fundamentals | Company figures such as revenue growth and margins. | Exit_Monitor |

## Good to know

- **First run:** if `Trade_Log` is still empty after the sync, the tracker fills it from your current IBKR positions. Each position becomes one buy at its average cost, dated with the Start Date setting.
- **Sync progress:** `state/state.json` stores the time of the last synced trade. The next run asks IBKR only for newer trades and skips any it already has.
- **Older trades:** IBKR's API returns only recent executions, so trades older than that window are not synced. Unhide `Trade_Log` and add them by hand, or use the first-run fill from positions.
- **`scripts/ibkr_smoketest.py`:** a placeholder that does not connect to IBKR yet.
