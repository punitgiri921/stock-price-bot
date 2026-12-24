"""Exception codes, taken from the price-rule-playground EXCEPTIONS list."""

# code: (title, stops the run?)
CODES = {
    "EX-01": ("Page not working", True),
    "EX-02": ("Dropdown missing or no companies", True),
    "EX-03": ("Company not shown after Search", False),
    "EX-04": ("Price blank, NaN or not a number", False),
    "EX-05": ("Price not refreshed", False),
    "EX-06": ("Expected price not found", False),
    "EX-07": ("Config file missing or invalid", True),
    "EX-08": ("Results file open in Excel", False),
    "EX-09": ("Unexpected error", True),
    "EX-11": ("Alert company not found", False),
    "EX-12": ("Email failed", False),
}


class BotError(Exception):
    """An error with an EX code. Codes marked 'stops' end the run with exit code 1."""

    code = "EX-09"

    def __init__(self, message: str):
        super().__init__(message)
        self.message = message

    @property
    def stops(self) -> bool:
        return CODES[self.code][1]


class PageNotWorking(BotError):
    code = "EX-01"


class DropdownMissing(BotError):
    code = "EX-02"


class CompanyNotShown(BotError):
    code = "EX-03"


class ConfigInvalid(BotError):
    code = "EX-07"
