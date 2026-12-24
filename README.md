# Stock Price Bot v2

A Playwright bot for the [RPA Stock Market challenge page](https://rpachallenge.com/assets/rpaStockMarket/index.html).
It checks the config, opens the page, takes 3 price readings per company, alerts when the alert company crosses the
threshold, decides BUY / SELL / HOLD from Reading 3, and saves one Excel row per reading.

**How the flow works:** the bot follows the
[price-rule-playground](https://github.com/punitgiri921/price-rule-playground) step for step. The playground is an
interactive flowchart of the same flow, with the rules, the exception codes EX-01 … EX-12, and a scenario button for
each case. Look there to see what the bot does at each step; the console log here uses the same step names.

BUY / SELL / HOLD are rule labels, not financial advice.

## Files

| File | What it does |
|---|---|
| `bot.py` | The flow: config check, readings, alert, decision, saving, summary, logging |
| `page.py` | All browser work; page selectors are at the top |
| `exceptions.py` | Exception codes |
| `config.json` | All settings |

## Setup (once, Windows)

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m playwright install chromium
```

## Run

```powershell
.\.venv\Scripts\python.exe bot.py              # uses config.json
.\.venv\Scripts\python.exe bot.py my.json      # uses another config file
```

Close `output\results.xlsx` in Excel before running; otherwise rows go to a backup file.

**Output:**
- **Console and `logs/run.log`:** one line per flowchart step, plus the alerts and the summary.
- **`output/results.xlsx`:** one row per reading.
- **`screenshots/`:** written when the run stops on an error.

Exit code 0 = run complete, 1 = run stopped.

## Settings (`config.json`)

| Key | Meaning |
|---|---|
| `url` | Challenge page |
| `headless` | `false` = visible browser |
| `page_timeout_seconds` | Page load timeout |
| `reading_interval_seconds` | Wait between readings. With 4 s, Exenon (starts at $78) stays above $70; use 30 to see an alert on Reading 3 |
| `retries` | 0–5 extra tries for page open, Select + Search and an invalid price |
| `threshold` | Alert threshold (exactly the threshold counts as above) |
| `alert_company` | The company checked for crossings |
| `email_to`, `email_from`, `email_subject_prefix` | Shown in the alert now; for real email later |
| `expected_prices` | Company → expected price for the decision |
| `results_file` | Must end in `results.xlsx` |

Company names are matched ignoring extra spaces, case and a trailing dot, so the page's `Exenon UI  Pharma.` matches
`Exenon UI Pharma`.

## Later

Deploy to AWS and send real alerts through SNS. Only the body of `send_alert()` in `bot.py` needs to change.
