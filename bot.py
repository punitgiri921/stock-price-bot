"""Stock price bot: the price-rule-playground flow (Steps 1-10) on the real challenge page.

Run:  python bot.py                (uses config.json)
      python bot.py other.json     (uses another config file)
Simulation of a rule only: BUY / SELL / HOLD are rule labels, not financial advice.
"""

import json
import logging
import re
import sys
import time
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook

from exceptions import CODES, CompanyNotShown, DropdownMissing, PageNotWorking
from page import StockPage, norm

BASE = Path(__file__).resolve().parent
COLUMNS = ["RunID", "Company", "ReadingNo", "Price", "LastUpdated", "CapturedAt",
           "BelowThreshold", "AlertSent", "Decision", "Status", "Error"]
WARNING_CODES = {"EX-05", "EX-06", "EX-08"}
QUESTION = {
    "cfgExists": "Config file there and readable", "settingsValid": "Settings valid",
    "pricesValid": "Expected prices valid", "pageOk": "Page loaded and Last Updated changing",
    "pageRetry": "Page retries left", "hasCompanies": "At least 1 company in the dropdown",
    "alertCoOk": "Alert company in the dropdown", "nameShown": "Company shown and price updated",
    "nameRetry": "Select + Search retries left", "priceValid": "Price is a number above zero",
    "priceRetry": "Price retries left", "lutChanged": "Last Updated changed", "ruleB": "Alert company",
    "crossed": "Crossed the threshold", "emailOk": "Alert sent", "isR3": "Reading 3",
    "r3Ok": "Reading 3 status OK", "ruleExists": "Expected price in config", "compare": "Price vs expected",
    "saved": "Saved", "moreReadings": "More readings", "moreCompanies": "More companies",
}

# ---------------------------------------------------------------- rules (ported from engine.ts)
NUMBER = re.compile(r"[-+]?(?:\d+\.?\d*|\.\d+)")


def _clean(raw) -> str:
    t = str(raw if raw is not None else "").strip().replace(",", "")
    return t[1:].strip() if t.startswith("$") else t


def parse_price(raw) -> Decimal | None:
    """Valid only when present, numeric, finite and greater than zero."""
    t = _clean(raw)
    if not NUMBER.fullmatch(t):
        return None
    n = Decimal(t)
    return n if n > 0 else None


def describe_invalid(raw) -> str:
    t = _clean(raw)
    if t == "":
        return "the value is blank"
    if not NUMBER.fullmatch(t):
        return f'"{t}" is not a finite number'
    return f'"{t}" is not greater than zero'


def show_raw(raw) -> str:
    return str(raw).strip() or "(blank)"


def money(n) -> str:
    return "—" if n is None else f"${n:.2f}"


def tries(n: int) -> str:
    return f"{n} tr{'y' if n == 1 else 'ies'}"


def side_of(price: Decimal, threshold: Decimal) -> str:
    """BELOW when strictly under the threshold; exactly the threshold counts as ABOVE."""
    return "BELOW" if price < threshold else "ABOVE"


def retries_of(cfg) -> int | None:
    t = str(cfg.get("retries", "")).strip()
    return int(t) if t.isdigit() and int(t) <= 5 else None


def settings_problem(cfg) -> str | None:
    if parse_price(cfg.get("reading_interval_seconds")) is None:
        return f"Interval is invalid: {describe_invalid(cfg.get('reading_interval_seconds'))}"
    if retries_of(cfg) is None:
        return f'Retries must be a whole number from 0 to 5, got "{cfg.get("retries")}"'
    if parse_price(cfg.get("threshold")) is None:
        return f"Threshold price is invalid: {describe_invalid(cfg.get('threshold'))}"
    path = str(cfg.get("results_file", "")).strip().replace("\\", "/")
    if not re.search(r"(^|/)results\.xlsx$", path, re.IGNORECASE):
        return f'Output path must end in results.xlsx, got "{path}"'
    return None


def rules_problem(cfg) -> str | None:
    prices = cfg.get("expected_prices")
    if not isinstance(prices, dict):
        return "expected_prices must be a list of company: price pairs"
    seen = set()
    for i, (name, price) in enumerate(prices.items(), start=1):
        if not name.strip():
            return f"Expected price row {i} has an empty company name"
        if norm(name) in seen:
            return f'Company "{name.strip()}" has more than one expected price'
        seen.add(norm(name))
        if parse_price(price) is None:
            return f'Expected price for "{name.strip()}" is invalid: {describe_invalid(price)}'
    return None


def expected_for(cfg, company: str) -> Decimal | None:
    for name, price in cfg["expected_prices"].items():
        if norm(name) == norm(company):
            return parse_price(price)
    return None


# ---------------------------------------------------------------- run
class Stop(Exception):
    """A run-stopping exception (EX-01, EX-02, EX-07, EX-09) that has already been recorded."""


class Bot:
    def __init__(self, config_path: Path):
        self.config_path = config_path
        self.run_id = datetime.now().strftime("RUN-%Y%m%d-%H%M%S")
        self.log = self._setup_logging()
        self.cfg: dict = {}
        self.page: StockPage | None = None
        self.names: list[str] | None = None
        self.ci = -1
        self.alert_check: bool | None = None
        self.alert_name = ""
        self.last_side: str | None = None
        self.last_good: Decimal | None = None
        self.rows: list[dict] = []
        self.done: set[tuple[int, int | None]] = set()
        self.exceptions: list[tuple[str, str]] = []
        self.emails: list[str] = []  # status per alert: SENT / FAILED
        self.save_target = "results"
        self.stopped: str | None = None

    # ------------------------------------------------------------ logging
    def _setup_logging(self) -> logging.Logger:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        (BASE / "logs").mkdir(exist_ok=True)
        log = logging.getLogger("bot")
        log.setLevel(logging.INFO)
        log.handlers.clear()
        console = logging.StreamHandler(sys.stdout)
        console.setFormatter(logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%H:%M:%S"))
        logfile = logging.FileHandler(BASE / "logs" / "run.log", encoding="utf-8")
        logfile.setFormatter(logging.Formatter(f"%(asctime)s %(levelname)-7s {self.run_id} %(message)s"))
        log.addHandler(console)
        log.addHandler(logfile)
        return log

    def step(self, where: str, text: str, code: str | None = None) -> None:
        level = logging.INFO if code is None else logging.WARNING if code in WARNING_CODES else logging.ERROR
        self.log.log(level, f"[{where}] {code + ' · ' if code else ''}{text}")

    def branch(self, where: str, node: str, answer: str, reason: str) -> None:
        self.log.info(f"[{where}] {QUESTION[node]}? {answer.upper()}: {reason}")

    def exception(self, where: str, code: str, text: str, action: str) -> None:
        self.exceptions.append((code, text))
        self.step(where, f"{text}. {action}", code)

    def stop(self, where: str, code: str, text: str, action: str) -> None:
        shot = self.page.screenshot(BASE / "screenshots" / f"{self.run_id}_{code}.png") if self.page else None
        self.exception(where, code, text, action + (f" Screenshot: {shot}" if shot else ""))
        self.stopped = code
        raise Stop()

    # ------------------------------------------------------------ Step 1-2: config check (EX-07)
    def check_config(self) -> None:
        self.step("CFG", "Program start. The config file is checked before the browser opens.")
        try:
            self.cfg = json.loads(self.config_path.read_text(encoding="utf-8-sig"))  # -sig: Notepad's BOM is fine
            if not isinstance(self.cfg, dict):
                raise ValueError("top level must be an object")
        except (OSError, ValueError) as exc:
            self.branch("CFG", "cfgExists", "no", f"{self.config_path.name} is missing or unreadable ({exc}).")
            self.stop("CFG", "EX-07", "Config file is missing or cannot be read", "The bot stops before the browser opens.")
        self.branch("CFG", "cfgExists", "yes", f"{self.config_path.name} is there and readable.")
        for node, problem in (("settingsValid", settings_problem), ("pricesValid", rules_problem)):
            p = problem(self.cfg)
            if p:
                self.branch("CFG", node, "no", p + ".")
                self.stop("CFG", "EX-07", p, "The bot stops before the browser opens.")
            self.branch("CFG", node, "yes", "All values are valid.")
        self.retries = retries_of(self.cfg)
        self.threshold = parse_price(self.cfg["threshold"])
        self.interval = float(parse_price(self.cfg["reading_interval_seconds"]))
        self.results = BASE / str(self.cfg["results_file"]).strip()
        self.backup = self.results.with_name(f"results_backup_{self.run_id}.xlsx")
        self.step("CFG", "Config check passed. The browser opens next.")

    # ------------------------------------------------------------ Steps 3, 1, 4: page and dropdown
    def open_page(self) -> None:
        self.page = StockPage(bool(self.cfg.get("headless", False)), float(self.cfg.get("page_timeout_seconds", 60)))
        for attempt in range(1, self.retries + 2):
            self.step("PAGE", "Step 3: open the page URL from the config file." if attempt == 1
                      else f"EX-01 retry {attempt - 1} of {self.retries}: waited 5 s and opened the page again.")
            try:
                self.page.open(str(self.cfg.get("url", "")))
                self.branch("PAGE", "pageOk", "yes", f"Try {attempt}: the page loaded and Last Updated is changing.")
                return
            except PageNotWorking as exc:
                self.branch("PAGE", "pageOk", "no", f"Try {attempt}: {exc.message}.")
            if attempt <= self.retries:
                self.branch("PAGE", "pageRetry", "yes", f"Page: {attempt - 1} of {self.retries} retries used, so try again.")
                time.sleep(5)
            else:
                self.branch("PAGE", "pageRetry", "no", f"Page: all {self.retries} retries used.")
        self.stop("PAGE", "EX-01", f"Page not working after {tries(self.retries + 1)}",
                  "Screenshot, log ERROR, close the browser and stop. Exit code 1.")

    def read_dropdown(self) -> None:
        self.step("PAGE", "Step 4: read the dropdown options, skipping the placeholder.")
        try:
            self.names = self.page.companies()
        except DropdownMissing as exc:
            self.branch("PAGE", "hasCompanies", "no", f"{exc.message}.")
            self.stop("PAGE", "EX-02", exc.message, "No retry: screenshot, log ERROR, close the browser and stop. Exit code 1.")
        self.branch("PAGE", "hasCompanies", "yes", f"{len(self.names)} company(ies) found: {', '.join(self.names)}.")
        target = str(self.cfg.get("alert_company", "")).strip()
        match = next((n for n in self.names if target and norm(n) == norm(target)), None)
        if match:
            self.alert_check, self.alert_name = True, match
            self.branch("PAGE", "alertCoOk", "yes", f'"{target}" from the config file is in the dropdown as "{match}".')
            return
        self.alert_check = False
        text = "Alert company in the config file is blank" if not target else \
            f'Alert company "{target}" from the config file is not in the dropdown'
        self.branch("PAGE", "alertCoOk", "no", f"{text}.")
        self.exception("PAGE", "EX-11", text, "Rule B is skipped for the whole run, so BelowThreshold and AlertSent "
                       "stay blank. Readings and decisions still run for every company.")

    # ------------------------------------------------------------ Steps 5-9: companies and readings
    def run_companies(self) -> None:
        for ci, company in enumerate(self.names):
            self.ci = ci
            if self.select_company(company):
                last_updated = None
                for r in range(1, 4):
                    if r > 1:
                        time.sleep(self.interval)
                    last_updated = self.reading(company, r, last_updated)
                    w = f"C{ci + 1}·R{r}"
                    if r < 3:
                        self.branch(w, "moreReadings", "yes", f"Reading {r} done; Reading {r + 1} is next.")
                    else:
                        self.branch(w, "moreReadings", "no", "All 3 readings are done for this company.")
            n = len(self.names)
            if ci + 1 < n:
                self.branch(f"C{ci + 1}", "moreCompanies", "yes", f"Company {ci + 1} of {n} done; the next one starts.")
            else:
                self.branch(f"C{ci + 1}", "moreCompanies", "no", f"All {n} companies are done.")

    def select_company(self, company: str) -> bool:
        w, n = f"C{self.ci + 1}", len(self.names)
        for attempt in range(1, self.retries + 2):
            self.step(w, f'Step 5: company {self.ci + 1} of {n}, "{company}". Select it and click Search once.'
                      if attempt == 1 else f'EX-03 retry {attempt - 1} of {self.retries}: select "{company}" and click Search again.')
            try:
                self.page.select(company)
                self.branch(w, "nameShown", "yes", f'Try {attempt}: "{company}" is shown and the price updated.')
                return True
            except CompanyNotShown as exc:
                self.branch(w, "nameShown", "no", f"Try {attempt}: {exc.message}.")
            if attempt <= self.retries:
                self.branch(w, "nameRetry", "yes", f"Select + Search: {attempt - 1} of {self.retries} retries used, so try again.")
            else:
                self.branch(w, "nameRetry", "no", f"Select + Search: all {self.retries} retries used.")
        text = f'"{company}" not shown after {tries(self.retries + 1)}'
        self.exception(w, "EX-03", text, "One FAILED row is written and the bot moves on to the next company.")
        self.save(self.new_row(company, None, Status="FAILED", CapturedAt=now(),
                               Error=f"EX-03 Company not shown after {tries(self.retries + 1)}"), w, quiet=True)
        return False

    def new_row(self, company: str, reading: int | None, **values) -> dict:
        row = {c: None for c in COLUMNS}
        row.update(RunID=self.run_id, Company=company, ReadingNo=reading)
        row.update(values)
        return row

    def reading(self, company: str, r: int, prev_updated: str | None) -> str:
        w = f"C{self.ci + 1}·R{r}"
        row = self.new_row(company, r)
        no_alert = None if self.alert_check is False else "No"
        attempt = 1
        while True:  # Step 6: read, with price retries (EX-04)
            raw, updated = self.page.read()
            row.update(LastUpdated=updated, CapturedAt=now())
            self.step(w, f"Step 6: Reading {r} of 3 for {company}{f' after the {self.interval:g} s interval' if r > 1 else ''}: "
                         f"price {show_raw(raw)}, Last Updated {updated}." if attempt == 1
                      else f"EX-04 retry {attempt - 1} of {self.retries}: read Reading {r} again: {show_raw(raw)}.")
            price = parse_price(raw)
            if price is not None:
                self.branch(w, "priceValid", "yes", f'Attempt {attempt}: "{show_raw(raw)}" is a number above zero.')
                break
            self.branch(w, "priceValid", "no", f"Attempt {attempt}: {describe_invalid(raw)}.")
            if attempt <= self.retries:
                self.branch(w, "priceRetry", "yes", f"Reading {r}: {attempt - 1} of {self.retries} retries used, so try again.")
                attempt += 1
                time.sleep(1)
                continue
            self.branch(w, "priceRetry", "no", f"Reading {r}: all {self.retries} retries used.")
            self.exception(w, "EX-04", f"Reading {r} for {company}: {describe_invalid(raw)} after {tries(attempt)}",
                           "Status PRICE_ERROR, no alert and no decision from this reading. The run continues.")
            row.update(Status="PRICE_ERROR", AlertSent=no_alert, Error=f"EX-04 Price {show_raw(raw)} after {tries(attempt)}")
            break

        if row["Status"] is None:
            if r == 1 or prev_updated is None:
                self.branch(w, "lutChanged", "yes", "Reading 1 has no earlier reading to compare, so it counts as changed.")
            elif updated != prev_updated:
                self.branch(w, "lutChanged", "yes", f"Last Updated {updated} is newer than the previous reading.")
            else:
                self.branch(w, "lutChanged", "no", f"Last Updated {updated} is the same as the previous reading.")
                self.exception(w, "EX-05", f"Reading {r} for {company}: Last Updated still {updated}",
                               "Status STALE, no alert and no decision from this reading.")
                row.update(Status="STALE", Price=price, AlertSent=no_alert, Error=f"EX-05 Last Updated unchanged ({updated})")
        if row["Status"] is None:
            row.update(Status="OK", Price=price)
            self.rule_b(w, company, r, row)
        if r == 3:
            self.rule_c(w, company, row)
        else:
            self.branch(w, "isR3", "no", f"This is Reading {r}; Rule C waits for Reading 3.")
        self.save(row, w)
        return updated

    def rule_b(self, w: str, company: str, r: int, row: dict) -> None:
        price, thr = row["Price"], self.threshold
        if self.alert_check is False:
            self.branch(w, "ruleB", "no", "The alert check is skipped for this run (EX-11).")
            return
        if company != self.alert_name:
            self.branch(w, "ruleB", "no", f'"{company}" is not the alert company "{self.alert_name}".')
            row["AlertSent"] = "No"
            return
        self.branch(w, "ruleB", "yes", f'"{company}" is the alert company, so check for a crossing.')
        side, t = side_of(price, thr), money(thr)
        row["BelowThreshold"] = "Yes" if side == "BELOW" else "No"
        at = f"below {t}" if side == "BELOW" else f"exactly {t}, which counts as above" if price == thr else f"above {t}"
        if self.last_side is None:
            crossed = side == "BELOW"
            reason = (f"First good reading: {money(price)} is {at}, so alert that it is below." if crossed else
                      f"First good reading: {money(price)} is {at}. This sets the starting side; no alert.")
        else:
            crossed = side != self.last_side
            reason = (f"Crossed {'down' if side == 'BELOW' else 'up'}: last good price {money(self.last_good)} was "
                      f"{self.last_side.lower()} {t}, now {money(price)} is {at}." if crossed else
                      f"Still on the same side: last good price {money(self.last_good)}, now {money(price)} is {at}.")
        self.branch(w, "crossed", "yes" if crossed else "no", reason)
        previous, self.last_side, self.last_good = self.last_good, side, price
        if not crossed:
            row["AlertSent"] = "No"
            self.step(w, f"No alert. Remembered side is {side}. AlertSent = No.")
            return
        try:
            self.send_alert(company, r, side, price, previous)
            self.emails.append("SENT")
            self.branch(w, "emailOk", "yes", "The alert went out.")
            row["AlertSent"] = "Yes"
        except Exception as exc:  # EX-12: no retry, the run goes on
            self.emails.append("FAILED")
            self.branch(w, "emailOk", "no", f"Sending failed: {exc}.")
            self.exception(w, "EX-12", f"Alert to {self.cfg.get('email_to') or '(no recipients)'} about {company} failed "
                           f"(Reading {r})", "Log ERROR, AlertSent = FAILED. The run goes on.")
            row.update(AlertSent="FAILED", Error="EX-12 Email failed")

    def send_alert(self, company: str, r: int, side: str, price: Decimal, previous: Decimal | None) -> None:
        """Local version: show the alert in the console and the log. Swap the body for AWS SNS later."""
        verb = "fell below" if side == "BELOW" else "rose above"
        thr = money(self.threshold)
        subject = f"{self.cfg.get('email_subject_prefix', '')} {company} {verb} {thr}".strip()
        body = (f"{company} {verb} {thr}: {'first reading' if previous is None else 'was ' + money(previous)}, "
                f"now {money(price)} at {now()} (Reading {r}). Run {self.run_id}.")
        for line in ("=" * 70, "ALERT (shown here; no real email is sent yet)",
                     f"To:      {self.cfg.get('email_to', '')}", f"From:    {self.cfg.get('email_from', '')}",
                     f"Subject: {subject}", f"Body:    {body}", "Status:  SENDING -> SENT", "=" * 70):
            self.log.warning(line)

    def rule_c(self, w: str, company: str, row: dict) -> None:
        self.branch(w, "isR3", "yes", "This is Reading 3, so Rule C runs now.")
        if row["Status"] != "OK":
            self.branch(w, "r3Ok", "no", f"Reading 3 has Status {row['Status']}, so there is no price to decide on.")
            row.update(Decision="NO_DECISION", Error=join(row["Error"], f"No decision: Reading 3 is {row['Status']}"))
            return
        self.branch(w, "r3Ok", "yes", "Reading 3 has Status OK, so its price can be used.")
        expected = expected_for(self.cfg, company)
        if expected is None:
            self.branch(w, "ruleExists", "no", f'The config file has no expected price for "{company}". Nothing is guessed.')
            text = f"No expected price for {company} in the config file"
            self.exception(w, "EX-06", text, "Decision = EXPECTED_PRICE_NOT_FOUND. The run goes on.")
            row.update(Decision="EXPECTED_PRICE_NOT_FOUND", Error=f"EX-06 {text}")
            return
        self.branch(w, "ruleExists", "yes", f"The config file has {company} at {money(expected)}.")
        price = row["Price"]
        answer, decision = (("below", "BUY") if price < expected else ("above", "SELL") if price > expected
                            else ("equal", "HOLD"))
        word = {"below": "is below", "above": "is above", "equal": "equals"}[answer]
        self.branch(w, "compare", answer, f"{money(price)} {word} {money(expected)}. Decision = {decision} (rule label only).")
        row["Decision"] = decision

    # ------------------------------------------------------------ Step 8: save (EX-08)
    def save(self, row: dict, w: str, quiet: bool = False) -> None:
        if not quiet:
            self.step(w, f"Step 8: append this row to {self.results if self.save_target == 'results' else self.backup} and save.")
        if self.save_target == "results":
            for attempt in range(4):
                try:
                    append_row(self.results, row)
                    if not quiet:
                        self.branch(w, "saved", "yes", f"Saved to {self.results.name}.")
                    self.finish_row(row, "results")
                    return
                except PermissionError:
                    if attempt < 3:
                        self.log.warning(f"[{w}] {self.results.name} is locked (open in Excel?). Retry {attempt + 1} of 3 in 5 s.")
                        time.sleep(5)
            self.branch(w, "saved", "no", f"{self.results.name} is open in Excel, so saving raised a permission error.")
            self.save_target = "backup"
            self.exception(w, "EX-08", f"{self.results.name} locked; saved to {self.backup}",
                           "Retried 3 times, 5 s apart. Later rows go to the backup file.")
        append_row(self.backup, row)
        self.finish_row(row, "backup")

    def finish_row(self, row: dict, where: str) -> None:
        self.rows.append({**row, "_saved": where})
        self.done.add((self.ci, row["ReadingNo"]))

    # ------------------------------------------------------------ Step 10: summary and main
    def not_processed(self) -> None:
        """EX-09: rows for readings that never ran."""
        failed = {r_ci for (r_ci, reading) in self.done if reading is None}
        for c in range(max(self.ci, 0), len(self.names or [])):
            if c in failed:
                continue
            for r in (1, 2, 3):
                if (c, r) not in self.done:
                    self.ci = c
                    try:
                        self.save(self.new_row(self.names[c], r, Status="NOT_PROCESSED"), "END", quiet=True)
                    except Exception as exc:
                        self.log.error(f"[END] Could not save NOT_PROCESSED row: {exc}")

    def summary(self) -> None:
        written = len(self.rows)
        backup = sum(1 for r in self.rows if r["_saved"] == "backup")
        sent, failed = self.emails.count("SENT"), self.emails.count("FAILED")
        per_company = []
        for company in self.names or []:
            rows = [r for r in self.rows if r["Company"] == company]
            r3 = next((r for r in rows if r["ReadingNo"] == 3), None)
            status = ("FAILED" if any(r["Status"] == "FAILED" for r in rows) else "not reached" if not rows
                      else "NOT_PROCESSED" if all(r["Status"] == "NOT_PROCESSED" for r in rows) else "done")
            per_company.append(f"{company}: {(r3 or {}).get('Decision') or status}")
        self.step("END", f"Step 10: summary — {written} row(s) written{f' ({backup} to the backup file)' if backup else ''}, "
                         f"{sent} email(s) sent{f' ({failed} failed)' if failed else ''}, {len(self.exceptions)} exception(s)."
                         f"{' Alert check skipped: alert company not found.' if self.alert_check is False else ''} "
                         f"{', '.join(per_company)}.")

    def run(self) -> int:
        try:
            self.check_config()
            self.open_page()
            self.read_dropdown()
            self.run_companies()
            self.summary()
        except Stop:
            pass
        except Exception as exc:  # EX-09
            self.log.exception("[ERROR] Unexpected error, full traceback:")
            try:
                self.stop("END", "EX-09", f"Unexpected error: {exc}",
                          "Screenshot, log the full error, close the browser in finally. Readings not reached are NOT_PROCESSED.")
            except Stop:
                self.not_processed()
        finally:
            if self.page:
                self.step("END", "Close the browser in a finally block, so it closes even after an error.")
                self.page.close()
        code = 1 if self.stopped else 0
        if self.stopped:
            self.step("END", f"Run stopped by {self.stopped} ({CODES[self.stopped][0]}). Exit code 1.")
        else:
            self.step("END", f"Run complete. Exit code 0. {self.emails.count('SENT')} email(s) sent, "
                             f"{len(self.rows)} row(s) written to "
                             f"{self.backup if self.save_target == 'backup' else self.results}.")
        return code


def now() -> str:
    return datetime.now().strftime("%H:%M:%S")


def join(a, b: str) -> str:
    return b if not a else f"{a}; {b}"


def append_row(path: Path, row: dict) -> None:
    """Append one row and save straight away. Raises PermissionError if the file is open in Excel."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        wb = load_workbook(path)
        ws = wb["Results"] if "Results" in wb.sheetnames else wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Results"
        ws.append(COLUMNS)
    ws.append([row[c] for c in COLUMNS])
    wb.save(path)


if __name__ == "__main__":
    config = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "config.json"
    sys.exit(Bot(config.resolve()).run())
