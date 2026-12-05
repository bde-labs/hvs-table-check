"""Fixed names and patterns shared by the readers."""
import re

LABELS = (
    "All housing units", "Vacant", "Year-round vacant", "For rent", "For sale only",
    "Rented or sold", "Held off market", "Occ'l use", "URE", "Other", "Seasonal",
    "Total occupied", "Owner", "Renter",
)
QUARTERS = ("1st", "2nd", "3rd", "4th")
YEAR_RE = re.compile(r"([0-9]{4})(?:[0-9]|r([1-9]))?")
WHOLE_RE = re.compile(r"[0-9]{1,12}")
RATE_RE = re.compile(r"[0-9]{1,3}(?:\.[0-9]{1,20})?")
FIRST_YEAR = 1965
LAST_YEAR = 2099
LEADER = ". \u2026\t"


def clean_label(text: str) -> str:
    """Strip leading and trailing dots, ellipses and spaces."""
    return text.strip(LEADER)


def vintage_key(vintage: str) -> int:
    return 0 if vintage == "orig" else int(vintage[1:])
