import re
from pathlib import Path
from collections import defaultdict

from openpyxl import load_workbook
from pptx import Presentation
from pptx.chart.data import ChartData, CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import PP_ALIGN, MSO_VERTICAL_ANCHOR
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


# File and folder settings
FILES_DIR = Path(__file__).resolve().parent
TEMPLATE_FILENAME = "template.pptx"
TEMPLATE_PATH = FILES_DIR / TEMPLATE_FILENAME
SPREADSHEETS_DIR = FILES_DIR / "spreadsheets"
SLIDESHOWS_DIR = FILES_DIR / "slideshows"
HISTORY_FILENAME = "history.xlsx"
HISTORY_PATH = FILES_DIR / HISTORY_FILENAME
WORKBOOK_EXTENSION = ".xlsx"
POWERPOINT_EXTENSION = ".pptx"

# Source history sheet and column names
SOURCE_HISTORY_SHEET_NAME = "Sheet1"
SOURCE_YEAR_COLUMN = "Year"
SOURCE_MONTH_COLUMN = "Month"
SOURCE_ACCOUNT_COLUMN = "AName"
SOURCE_PARTNER_COLUMN = "PName"
SOURCE_AMOUNT_COLUMN = "Amount"

# Target workbook sheet and column names
TARGET_FULL_DATA_SHEET = "Full data"
TARGET_LATEST_MONTH_SHEET = "Latest-Month"
TARGET_TWELVE_MONTH_SHEET = "12-Month"
TARGET_PARTNER_COLUMN = "PName"
TARGET_AMOUNT_COLUMN = "Amount"
TARGET_YEAR_MONTH_COLUMN = "Year-Month"
TARGET_MONTHLY_AMOUNT_COLUMN = "Amount"

# Internal keys
YEAR_KEY = "year"
MONTH_KEY = "month"
ACCOUNT_KEY = "account"
PARTNER_KEY = "partner"
AMOUNT_KEY = "amount"

# User-facing static text
ACCOUNT_REPORT_TITLE = "My Report here"
LATEST_MONTH_LABEL = "Latest month13"
PNAME_LABEL = "PName14"
TOP10_PERCENT_TITLE = "Latest-Month TOP10 Partner Percentages15"
TOP10_AMOUNT_TITLE = "Latest-Month TOP10 plus Others16"
OTHERS_LABEL = "Others17"
TWELVE_MONTH_TITLE = "12-Month Monthly Amount18"
MONTHLY_AMOUNT_LEGEND = "Monthly amount19"
SUCCESS_LABEL = "Created"

# Chart and layout settings
TOP_COUNT = 10
CHART_LEFT = Inches(0.7)
CHART_TOP = Inches(1.35)
CHART_WIDTH = Inches(7.8)
CHART_HEIGHT = Inches(4.5)
COMPACT_LEFT = Inches(0.9)
COMPACT_TOP = Inches(1.45)
COMPACT_WIDTH = Inches(7.4)
COMPACT_HEIGHT = Inches(4.2)
TABLE_HEIGHT = Inches(3.402)
TITLE_TOP = Inches(0.25)
TITLE_HEIGHT = Inches(0.75)
BLACK = RGBColor(0, 0, 0)
WHITE = RGBColor(255, 255, 255)
TITLE_FONT_SIZE = Pt(26)
SUBTITLE_FONT_SIZE = Pt(16)
SMALL_FONT_SIZE = Pt(12)
CHART_TITLE_FONT_SIZE = Pt(20)
FRONT_HEADER_LEFT = Inches(0.9)
FRONT_HEADER_TOP = Inches(2.35)
FRONT_HEADER_WIDTH = Inches(11.8)
FRONT_HEADER_LINE_HEIGHT = Inches(0.9)
FRONT_HEADER_SUBTITLE_GAP = Inches(0.05)
FRONT_HEADER_FIRST_FONT_SIZE = Pt(30)
FRONT_HEADER_SECOND_FONT_SIZE = Pt(18)


def safe_filename(value):
    value = re.sub(r"_+", "_", "".join(
        character if character.isalnum() else "_"
        for character in str(value)
    )).strip("_")
    return value or "Account"


def read_workbook(workbook_path):
    match = re.match(r"^(.*)_([0-9]{4}-([0-9]{2}))$", workbook_path.stem)
    if not match:
        raise ValueError(f"Invalid workbook filename: {workbook_path.name}")
    safe_account = match.group(1)
    year_month = match.group(2)
    year = int(year_month[:4])
    month = int(year_month[5:7])

    history_workbook = load_workbook(HISTORY_PATH, data_only=True)
    history_sheet = history_workbook[SOURCE_HISTORY_SHEET_NAME]
    history_headers = [str(cell.value) for cell in history_sheet[1]]
    history_account_index = history_headers.index(SOURCE_ACCOUNT_COLUMN)
    account = next(
        (
            str(values[history_account_index])
            for values in history_sheet.iter_rows(min_row=2, values_only=True)
            if safe_filename(str(values[history_account_index])) == safe_account
        ),
        safe_account,
    )
    history_workbook.close()

    workbook = load_workbook(workbook_path, data_only=True)
    latest_sheet = workbook[TARGET_LATEST_MONTH_SHEET]
    latest_headers = [str(cell.value) for cell in latest_sheet[1]]
    latest_indexes = {header: latest_headers.index(header) for header in latest_headers}

    latest_rows = []
    for values in list(latest_sheet.iter_rows(min_row=2, values_only=True)):
        latest_rows.append({
            YEAR_KEY: year,
            MONTH_KEY: month,
            ACCOUNT_KEY: account,
            PARTNER_KEY: str(values[latest_indexes[TARGET_PARTNER_COLUMN]]),
            AMOUNT_KEY: float(values[latest_indexes[TARGET_AMOUNT_COLUMN]]),
        })

    twelve_sheet = workbook[TARGET_TWELVE_MONTH_SHEET]
    twelve_headers = [str(cell.value) for cell in twelve_sheet[1]]
    twelve_indexes = {
        header: twelve_headers.index(header)
        for header in twelve_headers
    }
    monthly_rows = []
    for values in list(twelve_sheet.iter_rows(min_row=2, max_row=13, values_only=True)):
        monthly_rows.append({
            TARGET_YEAR_MONTH_COLUMN: str(values[twelve_indexes[TARGET_YEAR_MONTH_COLUMN]]),
            TARGET_MONTHLY_AMOUNT_COLUMN: float(values[twelve_indexes[TARGET_MONTHLY_AMOUNT_COLUMN]]),
        })

    workbook.close()
    if not latest_rows:
        raise ValueError(f"No latest-month rows in {workbook_path}")
    return latest_rows, monthly_rows


def clear_slide(slide):
    for shape in list(slide.shapes):
        slide.shapes._spTree.remove(shape._element)


def set_text_style(run, size, bold=False, color=BLACK):
    run.font.size = size
    run.font.bold = bold
    run.font.color.rgb = color


def add_title(slide, text):
    box = slide.shapes.add_textbox(
        CHART_LEFT,
        TITLE_TOP,
        CHART_WIDTH,
        TITLE_HEIGHT,
    )
    paragraph = box.text_frame.paragraphs[0]
    paragraph.text = text
    paragraph.alignment = PP_ALIGN.LEFT
    set_text_style(paragraph.runs[0], CHART_TITLE_FONT_SIZE, bold=True)


def populate_front_page(slide, account, year, month, partner_names):
    clear_slide(slide)

    first_line = slide.shapes.add_textbox(
        FRONT_HEADER_LEFT,
        FRONT_HEADER_TOP,
        FRONT_HEADER_WIDTH,
        FRONT_HEADER_LINE_HEIGHT,
    )
    first_frame = first_line.text_frame
    first_frame.vertical_anchor = MSO_VERTICAL_ANCHOR.MIDDLE
    first_frame.margin_left = 0
    first_frame.margin_right = 0
    first_paragraph = first_frame.paragraphs[0]
    first_paragraph.text = f"{ACCOUNT_REPORT_TITLE} {month:02d}/{year}"
    first_paragraph.alignment = PP_ALIGN.LEFT
    set_text_style(
        first_paragraph.runs[0],
        FRONT_HEADER_FIRST_FONT_SIZE,
        bold=True,
        color=BLACK,
    )

    second_line = slide.shapes.add_textbox(
        FRONT_HEADER_LEFT,
        FRONT_HEADER_TOP + FRONT_HEADER_LINE_HEIGHT + FRONT_HEADER_SUBTITLE_GAP,
        FRONT_HEADER_WIDTH,
        FRONT_HEADER_LINE_HEIGHT,
    )
    second_frame = second_line.text_frame
    second_frame.vertical_anchor = MSO_VERTICAL_ANCHOR.MIDDLE
    second_frame.margin_left = 0
    second_frame.margin_right = 0
    second_paragraph = second_frame.paragraphs[0]
    second_paragraph.text = account
    second_paragraph.alignment = PP_ALIGN.LEFT
    set_text_style(
        second_paragraph.runs[0],
        FRONT_HEADER_SECOND_FONT_SIZE,
        bold=False,
        color=BLACK,
    )


def add_pie_chart(slide, labels, values, title):
    clear_slide(slide)
    add_title(slide, title)
    chart_data = ChartData()
    chart_data.categories = labels
    chart_data.add_series(TARGET_AMOUNT_COLUMN, values)
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.PIE,
        COMPACT_LEFT,
        COMPACT_TOP,
        COMPACT_WIDTH,
        COMPACT_HEIGHT,
        chart_data,
    ).chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.RIGHT
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(9)
    chart.has_title = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.show_category_name = False
    plot.data_labels.show_value = False
    plot.data_labels.show_percentage = True
    plot.data_labels.number_format = "0%"
    plot.data_labels.font.size = Pt(9)


def add_partner_table(slide, labels, values):
    clear_slide(slide)
    add_title(slide, TOP10_AMOUNT_TITLE)
    table_shape = slide.shapes.add_table(
        len(labels) + 1,
        2,
        COMPACT_LEFT,
        COMPACT_TOP,
        COMPACT_WIDTH,
        TABLE_HEIGHT,
    )
    table = table_shape.table
    table.columns[0].width = Inches(5.2)
    table.columns[1].width = Inches(2.2)
    table.cell(0, 0).text = PNAME_LABEL
    table.cell(0, 1).text = TARGET_AMOUNT_COLUMN
    for row_index, (label, amount) in enumerate(zip(labels, values), start=1):
        table.cell(row_index, 0).text = label
        table.cell(row_index, 1).text = f"{amount:,.0f}"
    for row in table.rows:
        for cell in row.cells:
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.size = Pt(14)


def add_bar_chart(slide, monthly_rows):
    clear_slide(slide)
    add_title(slide, TWELVE_MONTH_TITLE)
    chart_data = CategoryChartData()
    chart_data.categories = [
        row[TARGET_YEAR_MONTH_COLUMN] for row in monthly_rows
    ]
    chart_data.add_series(
        MONTHLY_AMOUNT_LEGEND,
        [row[TARGET_MONTHLY_AMOUNT_COLUMN] for row in monthly_rows],
    )
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        COMPACT_LEFT,
        COMPACT_TOP,
        COMPACT_WIDTH,
        COMPACT_HEIGHT,
        chart_data,
    ).chart
    chart.has_title = False
    chart.has_legend = False
    chart.value_axis.has_major_gridlines = True
    chart.category_axis.tick_labels.font.size = Pt(9)
    chart.value_axis.tick_labels.font.size = Pt(9)


def main():
    SLIDESHOWS_DIR.mkdir(parents=True, exist_ok=True)
    workbook_paths = sorted(SPREADSHEETS_DIR.glob(f"*{WORKBOOK_EXTENSION}"))
    if not workbook_paths:
        raise ValueError("No split workbooks found")

    for workbook_path in workbook_paths:
        presentation = Presentation(str(TEMPLATE_PATH))
        if len(presentation.slides) != 4:
            raise ValueError("Template must contain exactly four slides")
        latest_rows, monthly_rows = read_workbook(workbook_path)
        account = latest_rows[0][ACCOUNT_KEY]
        year = latest_rows[0][YEAR_KEY]
        month = latest_rows[0][MONTH_KEY]

        partner_totals = defaultdict(float)
        for row in latest_rows:
            if row[PARTNER_KEY] == OTHERS_LABEL:
                continue
            partner_totals[row[PARTNER_KEY]] += row[AMOUNT_KEY]

        ranked = sorted(
            partner_totals.items(),
            key=lambda item: (-item[1], item[0]),
        )
        top = ranked[:TOP_COUNT]
        top_labels = [name for name, _ in top]
        top_values = [amount for _, amount in top]
        total = sum(partner_totals.values())
        top_total = sum(top_values)
        other_total = max(total - top_total, 0)
        amount_labels = top_labels + [OTHERS_LABEL]
        amount_values = top_values + [other_total]

        populate_front_page(
            presentation.slides[0],
            account,
            year,
            month,
            top_labels,
        )
        add_pie_chart(
            presentation.slides[1],
            top_labels,
            top_values,
            TOP10_PERCENT_TITLE,
        )
        add_partner_table(
            presentation.slides[2],
            amount_labels,
            amount_values,
        )
        add_bar_chart(presentation.slides[3], monthly_rows)

        safe_account = safe_filename(account)
        output_name = (
            f"{safe_account}_{year}-{month:02d}{POWERPOINT_EXTENSION}"
        )
        output_path = SLIDESHOWS_DIR / output_name
        presentation.save(str(output_path))
        print(f"{SUCCESS_LABEL}: {output_path}")


if __name__ == "__main__":
    main()
