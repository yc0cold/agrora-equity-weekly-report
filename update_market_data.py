from risk_sentiment import save_risk_sentiment
import time

import pandas as pd
import yfinance as yf
from openpyxl.styles import Alignment, Font, PatternFill
from tvDatafeed import Interval, TvDatafeed

from fetch_jpm_data import (
    OUTPUT_FILE,
    download_data,
    format_sheet,
    transform_data,
    update_history,
)


# Yahoo supplies the level and return columns. JPM supplies only the four
# characteristics columns. MSCI EAFE and MSCI EM are intentionally excluded.
YAHOO_INDICES = {
    "S&P 500": "^GSPC",
    "Dow Jones 30": "^DJI",
    "Russell 2000": "^RUT",
    "Russell 1000 Growth": "^RLG",
    "Russell 1000 Value": "^RLV",
    "NASDAQ": "^IXIC",
    "KOSPI": "^KS11",
    "KOSDAQ": "^KQ11",
}

PERFORMANCE_COLUMNS = [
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

CHARACTERISTIC_COLUMNS = [
    "NTM P/E",
    "P/B",
    "Div. Yld.",
    "Mkt. Cap (bn)",
]

YFINANCE_CACHE_DIR = OUTPUT_FILE.parent / ".yfinance-cache"

BREADTH_SYMBOLS = {
    "S5TW": "Above 20 DMA",
    "S5FI": "Above 50 DMA",
    "S5TH": "Above 200 DMA",
}

BREADTH_COLUMNS = [
    "As of",
    "Above 20 DMA",
    "Above 50 DMA",
    "Above 200 DMA",
]


def _close_on_or_before(close, target_date):
    """Return the last close on or before target_date."""

    eligible = close.loc[close.index.normalize() <= pd.Timestamp(target_date)]
    if eligible.empty:
        raise ValueError(f"No Yahoo close on or before {target_date:%Y-%m-%d}")
    return float(eligible.iloc[-1])


def _previous_week_friday(as_of):
    """Return the Friday of the week before the latest observation."""

    days_since_friday = (as_of.weekday() - 4) % 7
    if days_since_friday == 0:
        days_since_friday = 7
    return as_of - pd.Timedelta(days=days_since_friday)


def _download_yahoo_close(name, ticker):
    """Download and clean one Yahoo daily close series."""

    print(f"Downloading Yahoo Finance {ticker} ({name})...")
    history = yf.Ticker(ticker).history(
        period="2y",
        interval="1d",
        auto_adjust=False,
        actions=False,
    )

    if history.empty or "Close" not in history:
        raise ValueError(f"No Yahoo Finance close data returned for {ticker}.")

    close = pd.to_numeric(history["Close"], errors="coerce").dropna()
    if close.empty:
        raise ValueError(f"Yahoo Finance returned no valid closes for {ticker}.")

    # yfinance normally returns a timezone-aware index. Removing the timezone
    # makes date comparisons consistent across U.S. and Korean markets.
    close.index = pd.DatetimeIndex(close.index).tz_localize(None)
    close = close.sort_index()

    return close


def _calculate_yahoo_row(name, close, report_date):
    """Calculate the five price fields at a shared report date."""

    as_of = pd.Timestamp(report_date).normalize()
    current_close = _close_on_or_before(close, as_of)
    previous_week_end = _previous_week_friday(as_of)
    quarter_start = pd.Timestamp(
        year=as_of.year,
        month=((as_of.month - 1) // 3) * 3 + 1,
        day=1,
    )
    previous_quarter_end = quarter_start - pd.Timedelta(days=1)
    previous_year_end = pd.Timestamp(as_of.year - 1, 12, 31)
    one_year_ago = as_of - pd.DateOffset(years=1)

    def pct_return(reference_date):
        reference_close = _close_on_or_before(close, reference_date)
        return (current_close / reference_close - 1.0) * 100.0

    return {
        "As of": as_of.date().isoformat(),
        "Equities": name,
        "Level": current_close,
        "1 week": pct_return(previous_week_end),
        "QTD": pct_return(previous_quarter_end),
        "YTD": pct_return(previous_year_end),
        "1 year": pct_return(one_year_ago),
    }


def fetch_yahoo_performance():
    """Build the Yahoo level/return table in report row order."""

    YFINANCE_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    yf.set_tz_cache_location(str(YFINANCE_CACHE_DIR))

    closes = {
        name: _download_yahoo_close(name, ticker)
        for name, ticker in YAHOO_INDICES.items()
    }

    # Use one shared cut-off date. If one market is closed for a local holiday,
    # _close_on_or_before selects its last available close at that cut-off.
    report_date = min(
        pd.Timestamp(close.index[-1]).normalize()
        for close in closes.values()
    )
    rows = [
        _calculate_yahoo_row(name, closes[name], report_date)
        for name in YAHOO_INDICES
    ]
    return pd.DataFrame(rows)


def combine_yahoo_prices_with_jpm_characteristics(jpm_current, yahoo_current):
    """Combine Yahoo prices with JPM characteristics by index name."""

    required = {"Equities", *CHARACTERISTIC_COLUMNS}
    missing = sorted(required.difference(jpm_current.columns))
    if missing:
        raise ValueError(
            "JPM data is missing required columns: " + ", ".join(missing)
        )

    jpm_characteristics = (
        jpm_current.loc[
            ~jpm_current["Equities"].isin(["MSCI EAFE", "MSCI EM"]),
            ["Equities", *CHARACTERISTIC_COLUMNS],
        ]
        .drop_duplicates(subset=["Equities"], keep="last")
    )

    combined = yahoo_current.merge(
        jpm_characteristics,
        on="Equities",
        how="left",
        validate="one_to_one",
    )

    # KOSPI/KOSDAQ do not have JPM characteristics in the source report.
    us_rows = ~combined["Equities"].isin(["KOSPI", "KOSDAQ"])
    missing_characteristics = combined.loc[
        us_rows, CHARACTERISTIC_COLUMNS
    ].isna()
    if missing_characteristics.any().any():
        problems = []
        for row_position, column_position in zip(
            *missing_characteristics.to_numpy().nonzero()
        ):
            problems.append(
                f"{combined.loc[missing_characteristics.index[row_position], 'Equities']}:"
                f"{CHARACTERISTIC_COLUMNS[column_position]}"
            )
        raise ValueError(
            "Missing JPM characteristics after merge: " + ", ".join(problems)
        )

    return combined.reindex(columns=PERFORMANCE_COLUMNS)


def fetch_market_breadth():
    """Download S&P 500 market breadth data from TradingView."""

    print("\nDownloading TradingView market breadth data...")
    values = {}
    dates = []

    for symbol, column_name in BREADTH_SYMBOLS.items():
        data = None
        for attempt in range(1, 4):
            try:
                print(f"Downloading INDEX:{symbol} (attempt {attempt}/3)...")
                data = TvDatafeed().get_hist(
                    symbol=symbol,
                    exchange="INDEX",
                    interval=Interval.in_daily,
                    n_bars=5,
                )
                if data is not None and not data.empty:
                    break
                print(f"No data returned for INDEX:{symbol}. Retrying...")
            except Exception as error:
                print(f"TradingView connection failed for INDEX:{symbol}: {error}")

            if attempt < 3:
                wait_seconds = attempt * 3
                print(f"Waiting {wait_seconds} seconds...")
                time.sleep(wait_seconds)

        if data is None or data.empty:
            raise ValueError(
                f"No TradingView data returned for INDEX:{symbol} after 3 attempts."
            )

        latest_timestamp = pd.Timestamp(data.index[-1])
        latest_date = latest_timestamp.date().isoformat()
        latest_value = float(data["close"].iloc[-1])
        if not 0 <= latest_value <= 100:
            raise ValueError(f"Invalid breadth value for {symbol}: {latest_value}")

        values[column_name] = latest_value
        dates.append(latest_date)
        print(f"{column_name}: {latest_value:.2f}% | As of {latest_date}")
        time.sleep(2)

    if len(set(dates)) != 1:
        raise ValueError(
            "TradingView indicators have different dates: "
            + ", ".join(sorted(set(dates)))
        )

    return pd.DataFrame(
        [{"As of": dates[0], **values}],
        columns=BREADTH_COLUMNS,
    )


def load_breadth_history():
    """Load previously stored market breadth history."""

    if not OUTPUT_FILE.exists():
        return pd.DataFrame(columns=BREADTH_COLUMNS)
    try:
        history = pd.read_excel(
            OUTPUT_FILE,
            sheet_name="Breadth History",
            dtype={"As of": str},
        )
        return history.reindex(columns=BREADTH_COLUMNS)
    except ValueError:
        return pd.DataFrame(columns=BREADTH_COLUMNS)


def update_breadth_history(breadth_current):
    """Append breadth data without duplicating dates."""

    history = load_breadth_history()
    updated_history = pd.concat([history, breadth_current], ignore_index=True)
    return (
        updated_history.drop_duplicates(subset=["As of"], keep="last")
        .sort_values(by="As of", kind="stable")
        .reset_index(drop=True)
    )


def format_breadth_sheet(worksheet):
    """Format a current or historical breadth worksheet."""

    header_fill = PatternFill(fill_type="solid", fgColor="7399C6")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    worksheet.freeze_panes = "B2"
    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.sheet_view.showGridLines = False
    worksheet.row_dimensions[1].height = 24
    worksheet.column_dimensions["A"].width = 16
    for column_letter in ("B", "C", "D"):
        worksheet.column_dimensions[column_letter].width = 20

    for row in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row, column=1).alignment = Alignment(horizontal="center")
        for column in range(2, 5):
            cell = worksheet.cell(row=row, column=column)
            cell.number_format = '0.00"%"'
            cell.alignment = Alignment(horizontal="center")


def save_integrated_workbook(
    performance_current,
    performance_history,
    breadth_current,
    breadth_history,
):
    """Save all current and historical data in one workbook."""

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    writer_options = {"path": OUTPUT_FILE, "engine": "openpyxl"}
    if OUTPUT_FILE.exists():
        writer_options.update(mode="a", if_sheet_exists="replace")
    else:
        writer_options["mode"] = "w"

    with pd.ExcelWriter(**writer_options) as writer:
        performance_current.to_excel(
            writer, sheet_name="Market Performance", index=False
        )
        performance_history.to_excel(
            writer, sheet_name="Performance History", index=False
        )
        breadth_current.to_excel(writer, sheet_name="Market Breadth", index=False)
        breadth_history.to_excel(writer, sheet_name="Breadth History", index=False)

        format_sheet(writer.sheets["Market Performance"], performance_current)
        format_sheet(writer.sheets["Performance History"], performance_history)
        format_breadth_sheet(writer.sheets["Market Breadth"])
        format_breadth_sheet(writer.sheets["Breadth History"])

    print(f"\nWorkbook saved: {OUTPUT_FILE.resolve()}")


def main():
    try:
        print("Starting weekly market data update...")

        # JPM is still downloaded because it is the source of the four index
        # characteristics. All five price fields are replaced by Yahoo values.
        jpm_current = transform_data(download_data())
        yahoo_current = fetch_yahoo_performance()
        performance_current = combine_yahoo_prices_with_jpm_characteristics(
            jpm_current,
            yahoo_current,
        )
        performance_history = update_history(performance_current)

        breadth_current = fetch_market_breadth()
        breadth_history = update_breadth_history(breadth_current)

        save_integrated_workbook(
            performance_current,
            performance_history,
            breadth_current,
            breadth_history,
        )
        save_risk_sentiment()

        print("\nUpdate completed successfully.")
        print(f"Performance date: {performance_current['As of'].iloc[0]}")
        print(f"Breadth date: {breadth_current['As of'].iloc[0]}")
        print(f"Performance history rows: {len(performance_history)}")
        print(f"Breadth history rows: {len(breadth_history)}")

    except PermissionError:
        print(
            "\nThe Excel workbook is currently open. "
            "Close it and run the program again."
        )
        raise
    except Exception as error:
        print(f"\nUpdate failed: {error}")
        raise


if __name__ == "__main__":
    main()
