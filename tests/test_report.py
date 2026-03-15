"""
Tests for the Financial Report Generator.
Uses synthetic DataFrames — no live network calls.
"""

import pytest
import pandas as pd
import numpy as np
from pathlib import Path
from unittest.mock import patch, MagicMock
from datetime import datetime

from report import (
    analyse,
    load_from_csv,
    generate_pdf,
    generate_excel,
)


# ── Fixtures ──────────────────────────────────────────────────────────────────

def make_df(days: int = 100, start_price: float = 100.0, seed: int = 42) -> pd.DataFrame:
    """Generate a synthetic OHLCV DataFrame."""
    rng = np.random.default_rng(seed)
    dates = pd.bdate_range(start="2020-01-01", periods=days)
    close = start_price + np.cumsum(rng.normal(0, 1, days))
    close = np.maximum(close, 1.0)

    return pd.DataFrame({
        "Open":   close * rng.uniform(0.99, 1.01, days),
        "High":   close * rng.uniform(1.00, 1.02, days),
        "Low":    close * rng.uniform(0.98, 1.00, days),
        "Close":  close,
        "Volume": rng.integers(1_000_000, 10_000_000, days),
    }, index=dates)


@pytest.fixture
def sample_df():
    return make_df()


@pytest.fixture
def sample_analysis(sample_df):
    return analyse("AAPL", sample_df)


@pytest.fixture
def multi_analysis():
    return [
        analyse("AAPL", make_df(seed=1)),
        analyse("TSLA", make_df(seed=2)),
    ]


# ── analyse ───────────────────────────────────────────────────────────────────

class TestAnalyse:
    def test_returns_dict(self, sample_df):
        result = analyse("AAPL", sample_df)
        assert isinstance(result, dict)

    def test_contains_required_keys(self, sample_df):
        result = analyse("AAPL", sample_df)
        required = [
            "ticker", "period_start", "period_end", "trading_days",
            "current_price", "period_high", "period_low", "total_return_pct",
            "avg_daily_return", "best_day_pct", "worst_day_pct",
            "volatility_ann", "sma_20", "sma_50", "signal", "df"
        ]
        for key in required:
            assert key in result, f"Missing key: {key}"

    def test_ticker_stored_correctly(self, sample_df):
        result = analyse("TSLA", sample_df)
        assert result["ticker"] == "TSLA"

    def test_signal_is_bullish_or_bearish(self, sample_df):
        result = analyse("AAPL", sample_df)
        assert result["signal"] in ("BULLISH", "BEARISH")

    def test_period_high_gte_period_low(self, sample_df):
        result = analyse("AAPL", sample_df)
        assert result["period_high"] >= result["period_low"]

    def test_df_has_indicators(self, sample_df):
        result = analyse("AAPL", sample_df)
        df = result["df"]
        assert "SMA_20" in df.columns
        assert "SMA_50" in df.columns
        assert "Daily_Return" in df.columns
        assert "Cum_Return" in df.columns
        assert "Volatility" in df.columns

    def test_trading_days_matches_input(self, sample_df):
        result = analyse("AAPL", sample_df)
        assert result["trading_days"] == len(sample_df)

    def test_dates_are_strings(self, sample_df):
        result = analyse("AAPL", sample_df)
        datetime.strptime(result["period_start"], "%Y-%m-%d")
        datetime.strptime(result["period_end"], "%Y-%m-%d")

    def test_bullish_when_sma20_above_sma50(self):
        """Force a bullish scenario by using a strongly upward trending series."""
        dates = pd.bdate_range(start="2020-01-01", periods=100)
        close = np.linspace(100, 200, 100)  # Strong uptrend
        df = pd.DataFrame({"Close": close, "Open": close, "High": close * 1.01,
                           "Low": close * 0.99, "Volume": 1000000}, index=dates)
        result = analyse("AAPL", df)
        assert result["signal"] == "BULLISH"

    def test_bearish_when_sma20_below_sma50(self):
        """Force a bearish scenario by using a strongly downward trending series."""
        dates = pd.bdate_range(start="2020-01-01", periods=100)
        close = np.linspace(200, 100, 100)  # Strong downtrend
        df = pd.DataFrame({"Close": close, "Open": close, "High": close * 1.01,
                           "Low": close * 0.99, "Volume": 1000000}, index=dates)
        result = analyse("AAPL", df)
        assert result["signal"] == "BEARISH"


# ── load_from_csv ─────────────────────────────────────────────────────────────

class TestLoadFromCsv:
    def test_loads_long_format(self, tmp_path):
        """Long format: Date, Ticker, Close columns."""
        csv_file = tmp_path / "prices.csv"
        df = pd.DataFrame({
            "Date": ["2024-01-01", "2024-01-02", "2024-01-03"] * 2,
            "Ticker": ["AAPL"] * 3 + ["TSLA"] * 3,
            "Close": [180.0, 182.0, 179.0, 200.0, 205.0, 198.0],
            "Open":  [179.0, 181.0, 178.0, 199.0, 204.0, 197.0],
            "High":  [181.0, 183.0, 180.0, 201.0, 206.0, 199.0],
            "Low":   [178.0, 180.0, 177.0, 198.0, 203.0, 196.0],
            "Volume": [1000000] * 6,
        })
        df.to_csv(csv_file, index=False)

        data = load_from_csv(str(csv_file))
        assert "AAPL" in data
        assert "TSLA" in data
        assert len(data["AAPL"]) == 3

    def test_loads_wide_format(self, tmp_path):
        """Wide format: Date as first column, tickers as subsequent columns."""
        csv_file = tmp_path / "wide.csv"
        df = pd.DataFrame({
            "Date": ["2024-01-01", "2024-01-02", "2024-01-03"],
            "AAPL": [180.0, 182.0, 179.0],
            "TSLA": [200.0, 205.0, 198.0],
        })
        df.to_csv(csv_file, index=False)

        data = load_from_csv(str(csv_file))
        assert "AAPL" in data
        assert "TSLA" in data

    def test_raises_on_missing_file(self):
        with pytest.raises(FileNotFoundError):
            load_from_csv("nonexistent_file.csv")


# ── generate_pdf ──────────────────────────────────────────────────────────────

class TestGeneratePdf:
    def test_creates_pdf_file(self, tmp_path, multi_analysis):
        output = tmp_path / "test_report.pdf"
        generate_pdf(multi_analysis, output)
        assert output.exists()

    def test_pdf_has_nonzero_size(self, tmp_path, multi_analysis):
        output = tmp_path / "test_report.pdf"
        generate_pdf(multi_analysis, output)
        assert output.stat().st_size > 0

    def test_pdf_single_ticker(self, tmp_path, sample_analysis):
        output = tmp_path / "single.pdf"
        generate_pdf([sample_analysis], output)
        assert output.exists()


# ── generate_excel ────────────────────────────────────────────────────────────

class TestGenerateExcel:
    def test_creates_excel_file(self, tmp_path, multi_analysis):
        output = tmp_path / "test_report.xlsx"
        generate_excel(multi_analysis, output)
        assert output.exists()

    def test_excel_has_nonzero_size(self, tmp_path, multi_analysis):
        output = tmp_path / "test_report.xlsx"
        generate_excel(multi_analysis, output)
        assert output.stat().st_size > 0

    def test_excel_has_sheet_per_ticker(self, tmp_path, multi_analysis):
        output = tmp_path / "test_report.xlsx"
        generate_excel(multi_analysis, output)

        from openpyxl import load_workbook
        wb = load_workbook(output)
        sheet_names = wb.sheetnames
        assert "AAPL" in sheet_names
        assert "TSLA" in sheet_names

    def test_excel_single_ticker(self, tmp_path, sample_analysis):
        output = tmp_path / "single.xlsx"
        generate_excel([sample_analysis], output)
        assert output.exists()