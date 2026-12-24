"""All browser work for the challenge page. Selectors confirmed on the live page 2026-12-24."""

import time
from pathlib import Path

from playwright.sync_api import Error as PlaywrightError, sync_playwright

from exceptions import CompanyNotShown, DropdownMissing, PageNotWorking

DROPDOWN = "select#country"
SEARCH_BUTTON = ".navbar2 input[type='image']"
COMPANY_NAME = "#result"
PRICE = "#cnt"
LAST_UPDATED = "#CurDate"
PLACEHOLDER_VALUES = {"", "none"}  # the '----- Select -----' option has value "None"
TICK_WAIT_SECONDS = 5  # the page updates price and Last Updated every 3 s


def norm(name: str) -> str:
    """Collapse spaces, strip a trailing dot, ignore case: 'Exenon UI  Pharma.' -> 'exenon ui pharma'."""
    return " ".join(name.split()).rstrip(".").strip().lower()


class StockPage:
    def __init__(self, headless: bool, timeout_seconds: float):
        self._pw = sync_playwright().start()
        self._browser = self._pw.chromium.launch(headless=headless)
        self.page = self._browser.new_page()
        self.page.set_default_timeout(timeout_seconds * 1000)
        self.timeout_ms = timeout_seconds * 1000

    def _text(self, selector: str) -> str:
        return self.page.locator(selector).first.inner_text().strip()

    def _wait_for_tick(self, before: str, seconds: float) -> bool:
        """True once Last Updated differs from `before`."""
        deadline = time.monotonic() + seconds
        while time.monotonic() < deadline:
            if self._text(LAST_UPDATED) != before:
                return True
            self.page.wait_for_timeout(200)
        return False

    def open(self, url: str) -> None:
        """Step 3 + Step 1: load the page and check Last Updated is changing (EX-01 on failure)."""
        try:
            self.page.goto(url, timeout=self.timeout_ms)
            self.page.locator(LAST_UPDATED).first.wait_for(state="attached", timeout=self.timeout_ms)
            if not self._wait_for_tick(self._text(LAST_UPDATED), TICK_WAIT_SECONDS):
                raise PageNotWorking("Last Updated is not changing")
        except PlaywrightError as exc:
            raise PageNotWorking(f"Page did not load: {str(exc).splitlines()[0]}") from exc

    def companies(self) -> list[str]:
        """Step 4: dropdown option texts without the placeholder (EX-02 if none)."""
        if self.page.locator(DROPDOWN).count() == 0:
            raise DropdownMissing(f"Dropdown not found ({DROPDOWN})")
        options = self.page.eval_on_selector(
            DROPDOWN, "el => Array.from(el.options).map(o => [o.value, o.textContent.trim()])"
        )
        self._values = {text: value for value, text in options
                        if value.strip().lower() not in PLACEHOLDER_VALUES and text}
        names = list(self._values)
        if not names:
            raise DropdownMissing("Dropdown has only the placeholder option")
        return names

    def select(self, company: str) -> None:
        """Step 5: select + click Search once, wait (10 s) for the name and the first fresh price tick."""
        try:
            before = self._text(LAST_UPDATED)
            # select by value: Playwright compares labels with spaces collapsed, which misses 'Exenon UI  Pharma.'
            self.page.select_option(DROPDOWN, value=self._values[company])
            self.page.locator(SEARCH_BUTTON).first.click()
            deadline = time.monotonic() + 10
            while norm(self._text(COMPANY_NAME)) != norm(company):
                if time.monotonic() > deadline:
                    raise CompanyNotShown(f'"{company}" was not shown within 10 s')
                self.page.wait_for_timeout(200)
            if not self._wait_for_tick(before, max(0.5, deadline - time.monotonic())):
                raise CompanyNotShown(f'"{company}" shown but the price did not update within 10 s')
        except PlaywrightError as exc:
            raise CompanyNotShown(f'Select + Search failed for "{company}": {str(exc).splitlines()[0]}') from exc

    def read(self) -> tuple[str, str]:
        """Step 6: raw price text and Last Updated text."""
        return self._text(PRICE), self._text(LAST_UPDATED)

    def screenshot(self, path: Path) -> Path | None:
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            self.page.screenshot(path=str(path), full_page=True)
            return path
        except Exception:
            return None

    def close(self) -> None:
        try:
            self._browser.close()
        finally:
            self._pw.stop()
