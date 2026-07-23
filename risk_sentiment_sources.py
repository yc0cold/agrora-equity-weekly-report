"""Data-source clients and helpers for the risk sentiment pipeline."""

from io import StringIO

import pandas as pd
import requests


CNN_URL = (
    "https://production.dataviz.cnn.io/"
    "index/fearandgreed/graphdata"
)

CBOE_VIX_URL = (
    "https://cdn.cboe.com/api/global/us_indices/"
    "daily_prices/VIX_History.csv"
)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/149.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json,text/plain,*/*",
    "Referer": "https://edition.cnn.com/markets/fear-and-greed",
}


def classify_fear_and_greed(score):
    """Convert a Fear & Greed score into a sentiment label."""

    score = float(score)

    if score <= 25:
        return "Extreme Fear"
    if score <= 45:
        return "Fear"
    if score <= 55:
        return "Neutral"
    if score <= 75:
        return "Greed"

    return "Extreme Greed"


def format_timestamp(value):
    """Convert milliseconds, seconds or a string into YYYY-MM-DD."""

    if value is None:
        return None

    if isinstance(value, (int, float)):
        unit = "ms" if value > 10_000_000_000 else "s"

        return pd.to_datetime(
            value,
            unit=unit,
            utc=True,
        ).date().isoformat()

    return pd.to_datetime(
        value,
        utc=True,
    ).date().isoformat()


def fetch_cnn_data():
    """Fetch CNN Fear & Greed data."""

    print("Downloading CNN Fear & Greed data...")

    response = requests.get(
        CNN_URL,
        headers=HEADERS,
        timeout=30,
    )
    response.raise_for_status()

    data = response.json()

    print(f"CNN top-level keys: {list(data.keys())}")

    if "fear_and_greed" not in data:
        raise KeyError(
            "fear_and_greed was not found in the CNN response."
        )

    fear_and_greed = data["fear_and_greed"]

    required_fields = [
        "score",
        "previous_close",
        "previous_1_week",
        "previous_1_month",
        "previous_1_year",
    ]

    missing_fields = [
        field
        for field in required_fields
        if field not in fear_and_greed
    ]

    if missing_fields:
        raise KeyError(
            "Missing CNN fields: " + ", ".join(missing_fields)
        )

    periods = {
        "Current": fear_and_greed["score"],
        "Previous close": fear_and_greed["previous_close"],
        "1 week ago": fear_and_greed["previous_1_week"],
        "1 month ago": fear_and_greed["previous_1_month"],
        "1 year ago": fear_and_greed["previous_1_year"],
    }

    as_of = format_timestamp(
        fear_and_greed.get("timestamp")
    )

    print(f"\nCNN Fear & Greed | As of {as_of}")

    for period, score in periods.items():
        print(
            f"{period}: {float(score):.2f} "
            f"| {classify_fear_and_greed(score)}"
        )

    put_call_data = data.get("put_call_options", {}).get(
        "data",
        [],
    )

    if not put_call_data:
        raise ValueError(
            "CNN put_call_options time series was not found."
        )

    latest_put_call = put_call_data[-1]
    put_call_date = format_timestamp(latest_put_call.get("x"))
    put_call_value = float(latest_put_call["y"])

    print(
        f"\n5-day average put/call ratio: "
        f"{put_call_value:.4f} "
        f"| As of {put_call_date}"
    )

    return data


def fetch_cboe_vix():
    """Fetch official historical VIX prices from Cboe."""

    print("\nDownloading Cboe VIX history...")

    response = requests.get(
        CBOE_VIX_URL,
        headers={
            "User-Agent": HEADERS["User-Agent"],
            "Accept": "text/csv,*/*",
        },
        timeout=30,
    )
    response.raise_for_status()

    vix = pd.read_csv(StringIO(response.text))
    vix.columns = vix.columns.str.strip().str.upper()

    required_columns = ["DATE", "CLOSE"]

    missing_columns = [
        column
        for column in required_columns
        if column not in vix.columns
    ]

    if missing_columns:
        raise KeyError(
            "Missing Cboe columns: "
            + ", ".join(missing_columns)
        )

    vix["DATE"] = pd.to_datetime(
        vix["DATE"],
        errors="coerce",
    )
    vix["CLOSE"] = pd.to_numeric(
        vix["CLOSE"],
        errors="coerce",
    )

    vix = (
        vix.dropna(subset=["DATE", "CLOSE"])
        .sort_values("DATE")
        .reset_index(drop=True)
    )

    if len(vix) < 50:
        raise ValueError(
            "Not enough VIX observations to calculate a 50 DMA."
        )

    vix["VIX 50 DMA"] = (
        vix["CLOSE"]
        .rolling(window=50)
        .mean()
    )

    latest = vix.iloc[-1]

    print(
        f"VIX close: {latest['CLOSE']:.2f} "
        f"| As of {latest['DATE'].date().isoformat()}"
    )
    print(
        f"VIX 50 DMA: {latest['VIX 50 DMA']:.2f}"
    )

    return vix


def main():
    try:
        fetch_cnn_data()
        fetch_cboe_vix()

        print(
            "\nCNN and Cboe risk-sentiment data "
            "fetched successfully."
        )

    except requests.RequestException as error:
        print(f"\nNetwork error: {error}")
        raise

    except Exception as error:
        print(f"\nTest failed: {error}")
        raise


if __name__ == "__main__":
    main()
