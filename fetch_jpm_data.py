import json
from pathlib import Path

import pandas as pd
import requests
from openpyxl.styles import Alignment, Font, PatternFill


URL = (
    "https://am.jpmorgan.com/content/jpm-am-aem/americas/us/en/adv/"
    "insights/market-insights/market-updates/weekly-market-recap/"
    "jcr:content/root/responsivegrid/jpm_am_wmr.model.json"
)

TARGET_INDICES = [
    "S&P 500",
    "Dow Jones 30",
    "Russell 2000",
    "Russell 1000 Growth",
    "Russell 1000 Value",
    "MSCI EAFE",
    "MSCI EM",
    "NASDAQ",
]

OUTPUT_COLUMNS = [
    "As of",
    "Equities",
    "Level",
    "1 week",
    "QTD",
    "YTD",
    "1 year",
    "NTM P/E",
    "P/B",
    "Div. Yld.",
    "Mkt. Cap (bn)",
]

OUTPUT_FILE = Path("output") / "market_data.xlsx"


def download_data():
    """Download and decode the J.P. Morgan Weekly Market Recap JSON."""

    print("Downloading J.P. Morgan data...")

    response = requests.get(
        URL,
        headers={"User-Agent": "Mozilla/5.0"},
        timeout=30,
    )
    response.raise_for_status()

    outer_data = response.json()

    if "wmrJson" not in outer_data:
        raise KeyError("wmrJson was not found in the response.")

    weekly_data = json.loads(outer_data["wmrJson"])

    if "AsOf" not in weekly_data or "WMI" not in weekly_data:
        raise KeyError("The expected Weekly Market Recap structure was not found.")

    return weekly_data


def transform_data(weekly_data):
    """Combine Equities and Characteristics into one table."""

    as_of = weekly_data["AsOf"]
    wmi = weekly_data["WMI"]

    if "Equities" not in wmi or "Characteristics" not in wmi:
        raise KeyError("Equities or Characteristics data was not found.")

    combined = {index: {} for index in TARGET_INDICES}

    for item in wmi["Equities"]:
        index_name = item.get("Row")

        if index_name in combined:
            combined[index_name][item.get("Col")] = item.get("Value")

    for item in wmi["Characteristics"]:
        index_name = item.get("Row")

        if index_name in combined:
            combined[index_name][item.get("Col")] = item.get("Value")

    records = []

    for index_name in TARGET_INDICES:
        values = combined[index_name]

        if not values:
            raise ValueError(f"No data was found for {index_name}.")

        records.append(
            {
                "As of": as_of,
                "Equities": index_name,
                "Level": values.get("Level"),
                "1 week": values.get("1 week"),
                "QTD": values.get("QTD"),
                "YTD": values.get("YTD"),
                "1 year": values.get("1 year"),
                "NTM P/E": values.get("NTM P/E"),
                "P/B": values.get("P/B"),
                "Div. Yld.": values.get("Div. Yld."),
                "Mkt. Cap (bn)": values.get("Mkt. Cap (bn)"),
            }
        )

    dataframe = pd.DataFrame(records, columns=OUTPUT_COLUMNS)

    numeric_columns = [
        "Level",
        "1 week",
        "QTD",
        "YTD",
        "1 year",
        "NTM P/E",
        "P/B",
        "Div. Yld.",
        "Mkt. Cap (bn)",
    ]

    for column in numeric_columns:
        dataframe[column] = pd.to_numeric(
            dataframe[column],
            errors="coerce",
        )

    missing_values = dataframe[numeric_columns].isna()

    if missing_values.any().any():
        missing_locations = []

        for row_index, column in zip(*missing_values.to_numpy().nonzero()):
            index_name = dataframe.iloc[row_index]["Equities"]
            missing_locations.append(f"{index_name}: {numeric_columns[column]}")

        raise ValueError(
            "Missing or invalid values detected: "
            + ", ".join(missing_locations)
        )

    print(f"Data successfully transformed. As of: {as_of}")

    return dataframe


def load_history():
    """Load previously saved history if the Excel file exists."""

    if not OUTPUT_FILE.exists():
        return pd.DataFrame(columns=OUTPUT_COLUMNS)

    try:
        history = pd.read_excel(
            OUTPUT_FILE,
            sheet_name="Performance History",
            dtype={"As of": str},
        )

        return history.reindex(columns=OUTPUT_COLUMNS)

    except ValueError:
        return pd.DataFrame(columns=OUTPUT_COLUMNS)


def update_history(current_week):
    """Append the current data without duplicating date/index combinations."""

    history = load_history()

    updated_history = pd.concat(
        [history, current_week],
        ignore_index=True,
    )

    updated_history = updated_history.drop_duplicates(
        subset=["As of", "Equities"],
        keep="last",
    )

    updated_history = updated_history.sort_values(
        by=["As of", "Equities"],
        kind="stable",
    ).reset_index(drop=True)

    return updated_history


def format_sheet(worksheet, dataframe):
    """Apply basic professional formatting to an Excel sheet."""

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="0B315E",
    )
    header_font = Font(
        color="FFFFFF",
        bold=True,
    )

    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )

    worksheet.freeze_panes = "C2"
    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.sheet_view.showGridLines = False
    worksheet.row_dimensions[1].height = 24

    column_widths = {
        "A": 14,
        "B": 25,
        "C": 14,
        "D": 12,
        "E": 12,
        "F": 12,
        "G": 12,
        "H": 12,
        "I": 12,
        "J": 12,
        "K": 18,
    }

    for column_letter, width in column_widths.items():
        worksheet.column_dimensions[column_letter].width = width

    for row in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row, column=1).alignment = Alignment(
            horizontal="center"
        )

        for column in range(3, 12):
            worksheet.cell(row=row, column=column).number_format = "0.00"

    for row in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row, column=3).number_format = "#,##0.00"
        worksheet.cell(row=row, column=11).number_format = "#,##0.00"

        weekly_return = worksheet.cell(row=row, column=4)

        if isinstance(weekly_return.value, (int, float)):
            if weekly_return.value < 0:
                weekly_return.font = Font(color="FF0000")
            elif weekly_return.value > 0:
                weekly_return.font = Font(color="0000FF")


def save_excel(current_week, history):
    """Write the current data and history to the Excel workbook."""

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl",
        mode="w",
    ) as writer:
        current_week.to_excel(
            writer,
            sheet_name="Current Week",
            index=False,
        )
        history.to_excel(
            writer,
            sheet_name="History",
            index=False,
        )

        format_sheet(
            writer.sheets["Current Week"],
            current_week,
        )
        format_sheet(
            writer.sheets["History"],
            history,
        )

    print(f"Excel file saved: {OUTPUT_FILE.resolve()}")
    print(f"Current Week rows: {len(current_week)}")
    print(f"History rows: {len(history)}")


def main():
    try:
        weekly_data = download_data()
        current_week = transform_data(weekly_data)
        history = update_history(current_week)
        save_excel(current_week, history)

        print("Update completed successfully.")

    except requests.RequestException as error:
        print(f"Network error: {error}")
        raise

    except PermissionError:
        print(
            "The Excel file may currently be open. "
            "Close the file and run the program again."
        )
        raise

    except Exception as error:
        print(f"Update failed: {error}")
        raise


if __name__ == "__main__":
    main()