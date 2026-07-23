import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

from fetch_jpm_data import OUTPUT_FILE
from risk_sentiment_sources import (
    classify_fear_and_greed,
    fetch_cboe_vix,
    fetch_cnn_data,
    format_timestamp,
)


CURRENT_COLUMNS = [
    "Period",
    "Sentiment",
    "Score",
]

HISTORY_COLUMNS = [
    "As of",
    "Fear & Greed Score",
    "Sentiment",
    "Put/Call Ratio",
    "VIX Date",
    "VIX Close",
    "VIX 50 DMA",
]


def create_risk_sentiment_data():
    """Create current and historical risk-sentiment tables."""

    cnn_data = fetch_cnn_data()
    vix_data = fetch_cboe_vix()

    fear_greed = cnn_data["fear_and_greed"]

    periods = {
        "Current": fear_greed["score"],
        "Previous close": fear_greed["previous_close"],
        "1 week ago": fear_greed["previous_1_week"],
        "1 month ago": fear_greed["previous_1_month"],
        "1 year ago": fear_greed["previous_1_year"],
    }

    current_rows = []

    for period, score in periods.items():
        current_rows.append(
            {
                "Period": period,
                "Sentiment": classify_fear_and_greed(score),
                "Score": float(score),
            }
        )

    current_table = pd.DataFrame(
        current_rows,
        columns=CURRENT_COLUMNS,
    )

    # CNN put/call time series
    put_call_raw = cnn_data["put_call_options"]["data"]

    put_call_history = pd.DataFrame(put_call_raw)

    put_call_history["Date"] = pd.to_datetime(
        put_call_history["x"].apply(format_timestamp),
        errors="coerce",
        format="mixed",
        utc=True,
    ).dt.tz_convert(None).dt.normalize()
    put_call_history["Put/Call Ratio"] = pd.to_numeric(
        put_call_history["y"],
        errors="coerce",
    )

    put_call_history = (
        put_call_history[
            ["Date", "Put/Call Ratio"]
        ]
        .dropna()
        .drop_duplicates(subset=["Date"], keep="last")
        .sort_values("Date")
        .tail(365)
        .reset_index(drop=True)
    )

    # Cboe VIX time series
    vix_history = vix_data[
        ["DATE", "CLOSE", "VIX 50 DMA"]
    ].copy()

    vix_history.columns = [
        "Date",
        "VIX Close",
        "VIX 50 DMA",
    ]

    vix_history["Date"] = pd.to_datetime(
        vix_history["Date"],
        errors="coerce",
        format="mixed",
        utc=True,
    ).dt.tz_convert(None).dt.normalize()

    vix_history = (
        vix_history
        .dropna()
        .sort_values("Date")
        .tail(365)
        .reset_index(drop=True)
    )

    latest_put_call = put_call_history.iloc[-1]
    latest_vix = vix_history.iloc[-1]

    current_as_of = pd.to_datetime(
        format_timestamp(fear_greed.get("timestamp")),
        errors="coerce",
        format="mixed",
        utc=True,
    ).tz_convert(None).normalize()

    history_row = pd.DataFrame(
        [
            {
                "As of": current_as_of,
                "Fear & Greed Score": float(
                    fear_greed["score"]
                ),
                "Sentiment": classify_fear_and_greed(
                    fear_greed["score"]
                ),
                "Put/Call Ratio": float(
                    latest_put_call["Put/Call Ratio"]
                ),
                "VIX Date": latest_vix["Date"],
                "VIX Close": float(
                    latest_vix["VIX Close"]
                ),
                "VIX 50 DMA": float(
                    latest_vix["VIX 50 DMA"]
                ),
            }
        ],
        columns=HISTORY_COLUMNS,
    )

    return (
        current_table,
        history_row,
        put_call_history,
        vix_history,
    )


def load_risk_history():
    """Load prior Risk Sentiment History if it exists."""

    if not OUTPUT_FILE.exists():
        return pd.DataFrame(columns=HISTORY_COLUMNS)

    try:
        history = pd.read_excel(
            OUTPUT_FILE,
            sheet_name="Risk Sentiment History",
            parse_dates=["As of", "VIX Date"],
        )

        return history.reindex(columns=HISTORY_COLUMNS)

    except ValueError:
        return pd.DataFrame(columns=HISTORY_COLUMNS)


def format_risk_sheet(worksheet):
    """Apply basic formatting to a risk-sentiment sheet."""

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

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.sheet_view.showGridLines = False
    worksheet.row_dimensions[1].height = 24

    date_columns = {
        cell.column
        for cell in worksheet[1]
        if cell.value in {"Date", "As of", "VIX Date"}
    }
    for column_index in date_columns:
        for row_index in range(2, worksheet.max_row + 1):
            worksheet.cell(
                row=row_index,
                column=column_index,
            ).number_format = "yyyy-mm-dd"

    for column_cells in worksheet.columns:
        longest_value = max(
            len(str(cell.value or ""))
            for cell in column_cells
        )

        column_letter = column_cells[0].column_letter

        worksheet.column_dimensions[column_letter].width = min(
            max(longest_value + 3, 14),
            24,
        )


def save_risk_sentiment():
    """Add Risk Sentiment sheets to the existing workbook."""

    if not OUTPUT_FILE.exists():
        raise FileNotFoundError(
            "Run update_market_data.py first to create the workbook."
        )

    (
        current_table,
        new_history_row,
        put_call_history,
        vix_history,
    ) = create_risk_sentiment_data()

    prior_history = load_risk_history()

    risk_history = pd.concat(
        [prior_history, new_history_row],
        ignore_index=True,
    )

    risk_history = (
        risk_history
        .drop_duplicates(subset=["As of"], keep="last")
        .sort_values("As of")
        .reset_index(drop=True)
    )

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl",
        mode="a",
        # Keep the Excel chart objects on Put Call History and VIX History.
        # The crawler updates cell values in place so the chart series refresh
        # automatically instead of being deleted with the worksheet.
        if_sheet_exists="overlay",
    ) as writer:
        current_table.to_excel(
            writer,
            sheet_name="Risk Sentiment",
            index=False,
        )

        risk_history.to_excel(
            writer,
            sheet_name="Risk Sentiment History",
            index=False,
        )

        put_call_history.to_excel(
            writer,
            sheet_name="Put Call History",
            index=False,
        )

        vix_history.to_excel(
            writer,
            sheet_name="VIX History",
            index=False,
        )

        for sheet_name in [
            "Risk Sentiment",
            "Risk Sentiment History",
            "Put Call History",
            "VIX History",
        ]:
            format_risk_sheet(writer.sheets[sheet_name])

    print(f"\nRisk Sentiment sheets saved: {OUTPUT_FILE.resolve()}")


if __name__ == "__main__":
    save_risk_sentiment()
