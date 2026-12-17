from pathlib import Path
from openpyxl import Workbook


# File and sheet settings
FILES_DIR = Path(__file__).resolve().parent
HISTORY_FILENAME = "history.xlsx"
HISTORY_PATH = FILES_DIR / HISTORY_FILENAME
SOURCE_SHEET_NAME = "Sheet1"

# History column names
YEAR_COLUMN = "Year"
MONTH_COLUMN = "Month"
ACCOUNT_COLUMN = "AName"
PARTNER_COLUMN = "PName"
AMOUNT_COLUMN = "Amount"

# History generation settings
FIRST_YEAR = 2025
FIRST_MONTH = 11
MONTH_COUNT = 12
ACCOUNT_COUNT = 20
PARTNER_COUNT = 10
BASE_AMOUNT = 100000
MONTH_STEP = 1000
ACCOUNT_STEP = 100
PARTNER_STEP = 10

# User-facing/static text
SCRIPT_LABEL = "Generated history"


def build_year_months():
    result = []
    year = FIRST_YEAR
    month = FIRST_MONTH
    for _ in range(MONTH_COUNT):
        result.append((year, month))
        month += 1
        if month == 13:
            year += 1
            month = 1
    return result


def safe_sheet_value(value):
    return str(value)


def main():
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = SOURCE_SHEET_NAME
    worksheet.append([
        YEAR_COLUMN,
        MONTH_COLUMN,
        ACCOUNT_COLUMN,
        PARTNER_COLUMN,
        AMOUNT_COLUMN,
    ])

    months = build_year_months()
    for month_index, (year, month) in enumerate(months):
        for account_index in range(1, ACCOUNT_COUNT + 1):
            account_name = f"Test {account_index}"
            for partner_index in range(1, PARTNER_COUNT + 1):
                partner_name = f"Pal {partner_index}"
                amount = (
                    BASE_AMOUNT
                    + month_index * MONTH_STEP
                    + account_index * ACCOUNT_STEP
                    + partner_index * PARTNER_STEP
                )
                worksheet.append([
                    year,
                    month,
                    account_name,
                    partner_name,
                    amount,
                ])

    workbook.save(HISTORY_PATH)
    print(f"{SCRIPT_LABEL}: {HISTORY_PATH}")


if __name__ == "__main__":
    main()
