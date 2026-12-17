"""Create two small defect exports with one overlapping report."""

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

columns = [
    "Test #",
    "Build #",
    "Category",
    "Test Case",
    "Expected Result",
    "Actual Result",
    "Repeatable?",
    "Blocker?",
    "Test Owner",
]
login = [
    1,
    datetime(2024, 3, 12),
    "Login",
    "Sign in with valid credentials",
    "Dashboard opens",
    "Blank page",
    "Y",
    "YES",
    " Tester  A ",
]
search = [
    2,
    "3/12/2024",
    "Search",
    "Clear the query",
    "All results return",
    "List stays empty",
    "yes",
    "no",
    "Tester B",
]
cart = [
    3,
    "3-18-2024",
    "Checkout",
    "Remove the last item",
    "Cart is empty",
    "Page freezes",
    "n",
    "y",
    "Tester A",
]
profile = [
    4,
    "3/18/24",
    "Profile",
    "Edit display name",
    "Name changes",
    "Save button disabled",
    "yes",
    "yes",
    "Tester C",
]

exports = {"reports_a.xlsx": [login, search], "reports_b.xlsx": [login, cart, profile]}
if __name__ == "__main__":
    if any(Path(name).exists() for name in exports):
        raise SystemExit(
            "Move existing reports_a.xlsx and reports_b.xlsx before creating samples."
        )
    for name, rows in exports.items():
        book = Workbook()
        sheet = book.active
        sheet.append(columns)
        for row in rows:
            sheet.append(row)
        book.save(name)
        print(f"{name} contains {len(rows)} reports")
