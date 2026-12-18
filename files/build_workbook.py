import re
from datetime import date
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# File and folder settings
FILES_DIR = Path(__file__).resolve().parent
HISTORY_FILENAME = "history.xlsx"
HISTORY_PATH = FILES_DIR / HISTORY_FILENAME
SPREADSHEETS_DIR = FILES_DIR / "spreadsheets"
WORKBOOK_EXTENSION = ".xlsx"
ERROR_WORKBOOK_PREFIX = "errors_"
ERROR_WORKBOOK_SHEET_NAME = "Errors"
SOURCE_ROW_COLUMN = "Source row"
ERROR_REASON_COLUMN = "Error reason"
ERROR_EMPTY_VALUE_TEXT = "Empty or invalid source value"

# Source history sheet and column names
SOURCE_HISTORY_SHEET_NAME = "Sheet1"
SOURCE_YEAR_COLUMN = "Year"
SOURCE_MONTH_COLUMN = "Month"
SOURCE_ACCOUNT_COLUMN = "AName"
SOURCE_PARTNER_COLUMN = "PName"
SOURCE_AMOUNT_COLUMN = "Amount"
SOURCE_ERROR_COLUMN_NAMES = (
    SOURCE_YEAR_COLUMN,
    SOURCE_MONTH_COLUMN,
    SOURCE_ACCOUNT_COLUMN,
    SOURCE_PARTNER_COLUMN,
    SOURCE_AMOUNT_COLUMN,
)

# Target workbook sheet names
TARGET_FULL_DATA_SHEET = "Full data1"
TARGET_LATEST_MONTH_SHEET = "Latest-Month2"
TARGET_TWELVE_MONTH_SHEET = "12-Month3"

# Target workbook column names
TARGET_YEAR_COLUMN = "Year11"
TARGET_MONTH_COLUMN = "Month22"
TARGET_ACCOUNT_COLUMN = "AName33"
TARGET_PARTNER_COLUMN = "PName44"
TARGET_AMOUNT_COLUMN = "Amount55"
TARGET_YEAR_MONTH_COLUMN = "Year-Month66"
TARGET_MONTHLY_AMOUNT_COLUMN = "Amount77"
TARGET_PERCENTUAL_COLUMN = "Percentual88"

# Internal keys
YEAR_KEY = "year"
MONTH_KEY = "month"
ACCOUNT_KEY = "account"
PARTNER_KEY = "partner"
AMOUNT_KEY = "amount"
YEAR_MONTH_KEY = "year_month"

# Static text
SHEET_TITLE_PREFIX = "Account:"
REPORT_TOTAL_LABEL = "Total"
LATEST_MONTH_PIE_TITLE = "Latest-Month PName Amounts"
TWELVE_MONTH_CHART_TITLE = "12-Month"
OTHERS_LABEL = "Others"
SUCCESS_LABEL = "Created"

# Formatting
HEADER_FILL = "1F4E78"
HEADER_FONT_COLOR = "FFFFFF"
TABLE_HEADER_HEIGHT = 22
DATA_ROW_HEIGHT = 18
AMOUNT_FORMAT = "#0"
PERCENT_FORMAT = "0.00%"
TOP_COUNT = 10
PIE_CHART_HEIGHT = 14.4
PIE_CHART_WIDTH = 23.4
PIE_CHART_ANCHOR = "D2"


def safe_filename(value):
    value = re.sub(r"_+", "_", "".join(
        character if character.isalnum() else "_"
        for character in str(value)
    )).strip("_")
    return value or "Account"


def read_history():
    workbook = load_workbook(HISTORY_PATH, data_only=True)
    worksheet = workbook[SOURCE_HISTORY_SHEET_NAME]
    rows = list(worksheet.iter_rows(values_only=True))
    headers = [str(value) for value in rows[0]]
    required = {
        SOURCE_YEAR_COLUMN,
        SOURCE_MONTH_COLUMN,
        SOURCE_ACCOUNT_COLUMN,
        SOURCE_PARTNER_COLUMN,
        SOURCE_AMOUNT_COLUMN,
    }
    missing = required.difference(headers)
    if missing:
        raise ValueError(f"Missing required columns: {sorted(missing)}")
    indexes = {header: headers.index(header) for header in headers}
    grouped = {}
    errors = []
    for source_row, values in enumerate(rows[1:], start=2):
        source_values = {
            SOURCE_YEAR_COLUMN: values[indexes[SOURCE_YEAR_COLUMN]],
            SOURCE_MONTH_COLUMN: values[indexes[SOURCE_MONTH_COLUMN]],
            SOURCE_ACCOUNT_COLUMN: values[indexes[SOURCE_ACCOUNT_COLUMN]],
            SOURCE_PARTNER_COLUMN: values[indexes[SOURCE_PARTNER_COLUMN]],
            SOURCE_AMOUNT_COLUMN: values[indexes[SOURCE_AMOUNT_COLUMN]],
        }
        if any(value is None or str(value).strip() == "" for value in source_values.values()):
            error_values = [source_row]
            error_values.extend(
                source_values[column] for column in SOURCE_ERROR_COLUMN_NAMES
            )
            error_values.append(ERROR_EMPTY_VALUE_TEXT)
            errors.append(error_values)
            continue

        try:
            record = {
                YEAR_KEY: int(source_values[SOURCE_YEAR_COLUMN]),
                MONTH_KEY: int(source_values[SOURCE_MONTH_COLUMN]),
                ACCOUNT_KEY: str(source_values[SOURCE_ACCOUNT_COLUMN]).strip(),
                PARTNER_KEY: str(source_values[SOURCE_PARTNER_COLUMN]).strip(),
                AMOUNT_KEY: float(source_values[SOURCE_AMOUNT_COLUMN]),
            }
        except (TypeError, ValueError, OverflowError):
            error_values = [source_row]
            error_values.extend(
                source_values[column] for column in SOURCE_ERROR_COLUMN_NAMES
            )
            error_values.append(ERROR_EMPTY_VALUE_TEXT)
            errors.append(error_values)
            continue

        key = (
            record[YEAR_KEY],
            record[MONTH_KEY],
            record[ACCOUNT_KEY],
            record[PARTNER_KEY],
        )
        grouped[key] = grouped.get(key, 0) + record[AMOUNT_KEY]

    records = [
        {
            YEAR_KEY: year,
            MONTH_KEY: month,
            ACCOUNT_KEY: account,
            PARTNER_KEY: partner,
            AMOUNT_KEY: amount,
        }
        for (year, month, account, partner), amount in grouped.items()
    ]
    workbook.close()
    return records, errors


def get_rolling_months(records):
    unique = sorted(set((row[YEAR_KEY], row[MONTH_KEY]) for row in records))
    if len(unique) != 12:
        raise ValueError(f"Expected 12 months, found {len(unique)}")
    return unique


def style_header(worksheet):
    for cell in worksheet[1]:
        cell.fill = PatternFill("solid", fgColor=HEADER_FILL)
        cell.font = Font(bold=True, color=HEADER_FONT_COLOR)
        cell.alignment = Alignment(horizontal="center")
    worksheet.row_dimensions[1].height = TABLE_HEADER_HEIGHT


def autosize_columns(worksheet):
    for column_cells in worksheet.columns:
        length = max(len(str(cell.value or "")) for cell in column_cells)
        worksheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(length + 2, 30)


def write_full_data(worksheet, records):
    worksheet.append([
        TARGET_YEAR_COLUMN,
        TARGET_MONTH_COLUMN,
        TARGET_ACCOUNT_COLUMN,
        TARGET_PARTNER_COLUMN,
        TARGET_AMOUNT_COLUMN,
    ])
    grouped = {}
    for record in records:
        key = (
            record[YEAR_KEY],
            record[MONTH_KEY],
            record[ACCOUNT_KEY],
            record[PARTNER_KEY],
        )
        grouped[key] = grouped.get(key, 0) + record[AMOUNT_KEY]

    for (year, month, account, partner), amount in sorted(
        grouped.items(),
        key=lambda item: (
            item[0][0],
            item[0][1],
            item[0][2],
            -item[1],
            item[0][3],
        ),
    ):
        worksheet.append([
            year,
            month,
            account,
            partner,
            amount,
        ])
        worksheet.row_dimensions[worksheet.max_row].height = DATA_ROW_HEIGHT
    for row in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row, column=5).number_format = AMOUNT_FORMAT
    style_header(worksheet)
    autosize_columns(worksheet)
    worksheet.freeze_panes = "A2"


def write_latest_month(worksheet, records):
    worksheet.append([
        TARGET_PARTNER_COLUMN,
        TARGET_AMOUNT_COLUMN,
        TARGET_PERCENTUAL_COLUMN,
    ])
    grouped = {}
    for record in records:
        key = (
            record[YEAR_KEY],
            record[MONTH_KEY],
            record[ACCOUNT_KEY],
            record[PARTNER_KEY],
        )
        grouped[key] = grouped.get(key, 0) + record[AMOUNT_KEY]

    ordered = sorted(
        grouped.items(),
        key=lambda item: (
            item[0][0],
            item[0][1],
            item[0][2],
            -item[1],
            item[0][3],
        ),
    )
    monthly_grant_total = sum(amount for _, amount in ordered)
    top_amounts = ordered[:TOP_COUNT]
    other_amount = sum(amount for _, amount in ordered[TOP_COUNT:])
    if ordered:
        table_rows = top_amounts + [(
            (
                ordered[0][0][0],
                ordered[0][0][1],
                ordered[0][0][2],
                OTHERS_LABEL,
            ),
            other_amount,
        )]
    else:
        table_rows = [(
            (0, 0, "", OTHERS_LABEL),
            0,
        )]

    for (year, month, account, partner), amount in table_rows:
        percentage = amount / monthly_grant_total if monthly_grant_total else 0
        worksheet.append([
            partner,
            amount,
            percentage,
        ])
        worksheet.row_dimensions[worksheet.max_row].height = DATA_ROW_HEIGHT
    for row in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row, column=2).number_format = AMOUNT_FORMAT
        worksheet.cell(row=row, column=3).number_format = PERCENT_FORMAT
    style_header(worksheet)
    autosize_columns(worksheet)
    worksheet.freeze_panes = "A2"

    chart = PieChart()
    chart.title = LATEST_MONTH_PIE_TITLE
    chart.height = PIE_CHART_HEIGHT
    chart.width = PIE_CHART_WIDTH
    top_row_count = min(TOP_COUNT, worksheet.max_row - 1)
    data = Reference(worksheet, min_col=2, min_row=1, max_row=top_row_count + 1)
    labels = Reference(worksheet, min_col=1, min_row=2, max_row=top_row_count + 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(labels)
    chart.legend.position = "r"
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showLegendKey = True
    chart.dataLabels.showCatName = False
    chart.dataLabels.showSerName = False
    chart.dataLabels.showVal = True
    chart.dataLabels.showPercent = False
    chart.dataLabels.showLeaderLines = True
    chart.dataLabels.dLblPos = "bestFit"
    worksheet.add_chart(chart, PIE_CHART_ANCHOR)


def write_twelve_month(worksheet, monthly_totals):
    worksheet.append([TARGET_YEAR_MONTH_COLUMN, TARGET_MONTHLY_AMOUNT_COLUMN])
    for (year, month), amount in monthly_totals:
        worksheet.append([f"{year}-{month:02d}", amount])
        worksheet.row_dimensions[worksheet.max_row].height = DATA_ROW_HEIGHT
    total_row = worksheet.max_row + 2
    worksheet.cell(row=total_row, column=1, value=REPORT_TOTAL_LABEL)
    worksheet.cell(
        row=total_row,
        column=2,
        value=sum(amount for _, amount in monthly_totals),
    )
    for row in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row, column=2).number_format = AMOUNT_FORMAT
    style_header(worksheet)
    autosize_columns(worksheet)

    chart = BarChart()
    chart.title = TWELVE_MONTH_CHART_TITLE
    chart.y_axis.title = TARGET_AMOUNT_COLUMN
    chart.x_axis.title = TARGET_YEAR_MONTH_COLUMN
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1
    chart.height = 10
    chart.width = 16
    data = Reference(worksheet, min_col=2, min_row=1, max_row=13)
    categories = Reference(worksheet, min_col=1, min_row=2, max_row=13)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.legend = None
    worksheet.add_chart(chart, "D2")


def write_error_workbook(error_rows):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = ERROR_WORKBOOK_SHEET_NAME
    worksheet.append([
        SOURCE_ROW_COLUMN,
        *SOURCE_ERROR_COLUMN_NAMES,
        ERROR_REASON_COLUMN,
    ])
    for error_row in error_rows:
        worksheet.append(error_row)
    style_header(worksheet)
    autosize_columns(worksheet)
    worksheet.freeze_panes = "A2"

    current_date = date.today().isoformat()
    output_name = f"{ERROR_WORKBOOK_PREFIX}{current_date}{WORKBOOK_EXTENSION}"
    output_path = FILES_DIR / output_name
    workbook.save(output_path)
    print(f"{SUCCESS_LABEL}: {output_path}")


def main():
    SPREADSHEETS_DIR.mkdir(parents=True, exist_ok=True)
    records, error_rows = read_history()
    if error_rows:
        write_error_workbook(error_rows)
    months = get_rolling_months(records)
    latest_month = months[-1]

    accounts = sorted(set(row[ACCOUNT_KEY] for row in records))
    for account in accounts:
        account_records = [
            row for row in records
            if row[ACCOUNT_KEY] == account
            and (row[YEAR_KEY], row[MONTH_KEY]) in months
        ]
        latest_records = [
            row for row in account_records
            if (row[YEAR_KEY], row[MONTH_KEY]) == latest_month
        ]
        monthly_totals = []
        for year, month in months:
            monthly_totals.append((
                (year, month),
                sum(
                    row[AMOUNT_KEY] for row in account_records
                    if (row[YEAR_KEY], row[MONTH_KEY]) == (year, month)
                ),
            ))

        safe_account = safe_filename(account)
        year, month = latest_month
        output_name = f"{safe_account}_{year}-{month:02d}{WORKBOOK_EXTENSION}"
        output_path = SPREADSHEETS_DIR / output_name

        workbook = Workbook()
        full_sheet = workbook.active
        full_sheet.title = TARGET_FULL_DATA_SHEET
        write_full_data(full_sheet, account_records)

        latest_sheet = workbook.create_sheet(TARGET_LATEST_MONTH_SHEET)
        write_latest_month(latest_sheet, latest_records)

        twelve_sheet = workbook.create_sheet(TARGET_TWELVE_MONTH_SHEET)
        write_twelve_month(twelve_sheet, monthly_totals)

        workbook.save(output_path)
        print(f"{SUCCESS_LABEL}: {output_path}")


if __name__ == "__main__":
    main()
