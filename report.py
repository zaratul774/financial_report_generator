"""
Financial Report Generator
Generates professional financial reports in PDF and Excel format.
Accepts either live data from yfinance or a CSV file as input.

Usage:
    # Live data
    python report.py --tickers AAPL TSLA MSFT --period 1y

    # From CSV
    python report.py --csv data/prices.csv

    # Specific formats
    python report.py --tickers AAPL --period 6mo --format pdf
    python report.py --tickers AAPL --period 6mo --format excel
    python report.py --tickers AAPL --period 6mo --format both
"""

import argparse
import logging
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")  # Non-interactive backend for file generation
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.backends.backend_pdf import PdfPages
import yfinance as yf
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference


# ── Logging ───────────────────────────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

# ── Output directory ──────────────────────────────────────────────────────────

OUTPUT_DIR = Path(__file__).parent / "reports"
OUTPUT_DIR.mkdir(exist_ok=True)


# ── Data loading ──────────────────────────────────────────────────────────────

def load_from_yfinance(tickers: list[str], period: str) -> dict[str, pd.DataFrame]:
    """
    Fetch historical OHLCV data for a list of tickers.

    Returns:
        Dict mapping ticker -> DataFrame
    """
    data = {}
    for ticker in tickers:
        logger.info(f"[{ticker}] Fetching {period} of data ...")
        df = yf.download(ticker, period=period, progress=False, auto_adjust=True)

        if df.empty:
            logger.warning(f"[{ticker}] No data returned — skipping.")
            continue

        if isinstance(df.columns, pd.MultiIndex):
            df.columns = df.columns.get_level_values(0)

        data[ticker] = df
        logger.info(f"[{ticker}] {len(df)} trading days loaded.")

    return data


def load_from_csv(csv_path: str) -> dict[str, pd.DataFrame]:
    """
    Load price data from a CSV file.

    Expected CSV format:
        Date, Ticker, Open, High, Low, Close, Volume
    OR a wide format with Date as index and tickers as columns (Close prices).

    Returns:
        Dict mapping ticker -> DataFrame
    """
    path = Path(csv_path)
    if not path.exists():
        raise FileNotFoundError(f"CSV file not found: {csv_path}")

    df = pd.read_csv(path)
    logger.info(f"Loaded CSV: {len(df)} rows, columns: {list(df.columns)}")

    data = {}

    # Long format: Date, Ticker, Close (and optionally OHLV)
    if "Ticker" in df.columns or "ticker" in df.columns:
        ticker_col = "Ticker" if "Ticker" in df.columns else "ticker"
        date_col = "Date" if "Date" in df.columns else "date"

        df[date_col] = pd.to_datetime(df[date_col])

        for ticker in df[ticker_col].unique():
            ticker_df = df[df[ticker_col] == ticker].copy()
            ticker_df = ticker_df.set_index(date_col).sort_index()

            # Rename columns to standard names if needed
            col_map = {c.lower(): c.capitalize() for c in ticker_df.columns}
            ticker_df = ticker_df.rename(columns={k: v for k, v in {
                "open": "Open", "high": "High", "low": "Low",
                "close": "Close", "volume": "Volume"
            }.items() if k in ticker_df.columns})

            data[ticker.upper()] = ticker_df
            logger.info(f"[{ticker}] {len(ticker_df)} rows loaded from CSV.")

    # Wide format: Date as index, one column per ticker (Close prices)
    else:
        date_col = df.columns[0]
        df[date_col] = pd.to_datetime(df[date_col])
        df = df.set_index(date_col).sort_index()

        for col in df.columns:
            ticker_df = pd.DataFrame({"Close": df[col].dropna()})
            data[col.upper()] = ticker_df
            logger.info(f"[{col}] {len(ticker_df)} rows loaded from CSV.")

    return data


# ── Analysis ──────────────────────────────────────────────────────────────────

def analyse(ticker: str, df: pd.DataFrame) -> dict:
    """
    Compute technical indicators and summary statistics.

    Returns:
        Dict with all computed metrics and the enriched DataFrame
    """
    df = df.copy()
    close = df["Close"]

    # Indicators
    df["SMA_20"]       = close.rolling(20).mean()
    df["SMA_50"]       = close.rolling(50).mean()
    df["Daily_Return"] = close.pct_change() * 100
    df["Volatility"]   = df["Daily_Return"].rolling(20).std() * (252 ** 0.5)
    df["Cum_Return"]   = ((close / close.iloc[0]) - 1) * 100

    returns = df["Daily_Return"].dropna()
    current = float(close.iloc[-1])
    start   = float(close.iloc[0])

    sma_20 = float(df["SMA_20"].dropna().iloc[-1])
    sma_50 = float(df["SMA_50"].dropna().iloc[-1])

    return {
        "ticker":           ticker,
        "period_start":     df.index[0].strftime("%Y-%m-%d"),
        "period_end":       df.index[-1].strftime("%Y-%m-%d"),
        "trading_days":     len(df),
        "current_price":    round(current, 2),
        "period_high":      round(float(close.max()), 2),
        "period_low":       round(float(close.min()), 2),
        "total_return_pct": round(((current - start) / start) * 100, 2),
        "avg_daily_return": round(float(returns.mean()), 4),
        "best_day_pct":     round(float(returns.max()), 2),
        "worst_day_pct":    round(float(returns.min()), 2),
        "volatility_ann":   round(float(df["Volatility"].dropna().iloc[-1]), 2),
        "sma_20":           round(sma_20, 2),
        "sma_50":           round(sma_50, 2),
        "signal":           "BULLISH" if sma_20 > sma_50 else "BEARISH",
        "df":               df,
    }


# ── PDF generation ────────────────────────────────────────────────────────────

def _make_price_chart(ticker: str, df: pd.DataFrame, ax: plt.Axes):
    """Draw price + moving averages on an axes object."""
    ax.plot(df.index, df["Close"],  label="Close",  color="#2196F3", linewidth=1.5)
    ax.plot(df.index, df["SMA_20"], label="SMA 20", color="#FF9800", linewidth=1, linestyle="--")
    ax.plot(df.index, df["SMA_50"], label="SMA 50", color="#F44336", linewidth=1, linestyle="--")
    ax.set_title(f"{ticker} — Price & Moving Averages", fontweight="bold")
    ax.set_ylabel("Price (USD)")
    ax.legend(fontsize=8)
    ax.grid(True, alpha=0.3)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=2))


def _make_returns_chart(ticker: str, df: pd.DataFrame, ax: plt.Axes):
    """Draw cumulative returns on an axes object."""
    ax.plot(df.index, df["Cum_Return"], color="#4CAF50", linewidth=1.5)
    ax.axhline(0, color="gray", linewidth=0.5, linestyle="--")
    ax.fill_between(df.index, df["Cum_Return"], 0,
                    where=df["Cum_Return"] >= 0, alpha=0.2, color="#4CAF50")
    ax.fill_between(df.index, df["Cum_Return"], 0,
                    where=df["Cum_Return"] < 0,  alpha=0.2, color="#F44336")
    ax.set_title(f"{ticker} — Cumulative Return (%)", fontweight="bold")
    ax.set_ylabel("Return (%)")
    ax.grid(True, alpha=0.3)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=2))


def generate_pdf(analyses: list[dict], output_path: Path):
    """
    Generate a multi-page PDF report.

    Each ticker gets:
      - Page 1: Summary statistics table
      - Page 2: Price chart + cumulative returns chart
    """
    logger.info(f"Generating PDF report: {output_path}")

    with PdfPages(output_path) as pdf:
        # ── Cover page ──
        fig, ax = plt.subplots(figsize=(11, 8.5))
        ax.axis("off")
        fig.patch.set_facecolor("#1a1a2e")

        now = datetime.now().strftime("%B %d, %Y")
        tickers_str = ", ".join(a["ticker"] for a in analyses)

        ax.text(0.5, 0.65, "Financial Analysis Report",
                ha="center", va="center", fontsize=28, fontweight="bold",
                color="white", transform=ax.transAxes)
        ax.text(0.5, 0.52, tickers_str,
                ha="center", va="center", fontsize=16,
                color="#90CAF9", transform=ax.transAxes)
        ax.text(0.5, 0.42, f"Generated: {now}",
                ha="center", va="center", fontsize=12,
                color="#B0BEC5", transform=ax.transAxes)

        pdf.savefig(fig, facecolor=fig.get_facecolor())
        plt.close(fig)

        # ── Per-ticker pages ──
        for result in analyses:
            ticker = result["ticker"]
            df     = result["df"]

            # Summary table page
            fig, ax = plt.subplots(figsize=(11, 8.5))
            ax.axis("off")

            table_data = [
                ["Metric", "Value"],
                ["Period", f"{result['period_start']} → {result['period_end']}"],
                ["Trading Days", str(result["trading_days"])],
                ["Current Price", f"${result['current_price']}"],
                ["Period High", f"${result['period_high']}"],
                ["Period Low", f"${result['period_low']}"],
                ["Total Return", f"{result['total_return_pct']}%"],
                ["Avg Daily Return", f"{result['avg_daily_return']}%"],
                ["Best Day", f"+{result['best_day_pct']}%"],
                ["Worst Day", f"{result['worst_day_pct']}%"],
                ["Volatility (ann.)", f"{result['volatility_ann']}%"],
                ["SMA 20", f"${result['sma_20']}"],
                ["SMA 50", f"${result['sma_50']}"],
                ["Signal", result["signal"]],
            ]

            table = ax.table(
                cellText=table_data[1:],
                colLabels=table_data[0],
                cellLoc="center",
                loc="center",
                colWidths=[0.4, 0.4],
            )
            table.auto_set_font_size(False)
            table.set_fontsize(11)
            table.scale(1, 1.8)

            # Style header
            for j in range(2):
                table[0, j].set_facecolor("#1565C0")
                table[0, j].set_text_props(color="white", fontweight="bold")

            # Highlight signal row
            signal_row = len(table_data) - 1
            signal_color = "#1B5E20" if result["signal"] == "BULLISH" else "#B71C1C"
            for j in range(2):
                table[signal_row, j].set_facecolor(signal_color)
                table[signal_row, j].set_text_props(color="white", fontweight="bold")

            ax.set_title(f"{ticker} — Summary Statistics",
                         fontsize=16, fontweight="bold", pad=20)
            pdf.savefig(fig)
            plt.close(fig)

            # Charts page
            fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(11, 8.5))
            fig.suptitle(f"{ticker} — Charts", fontsize=14, fontweight="bold")

            _make_price_chart(ticker, df, ax1)
            _make_returns_chart(ticker, df, ax2)

            fig.autofmt_xdate()
            plt.tight_layout()
            pdf.savefig(fig)
            plt.close(fig)

    logger.info(f"PDF saved: {output_path}")


# ── Excel generation ──────────────────────────────────────────────────────────

def _xl_header_style() -> tuple:
    """Return header font and fill for Excel."""
    font   = Font(bold=True, color="FFFFFF", size=11)
    fill   = PatternFill("solid", fgColor="1565C0")
    align  = Alignment(horizontal="center", vertical="center")
    return font, fill, align


def _xl_border() -> Border:
    side = Side(style="thin", color="BDBDBD")
    return Border(left=side, right=side, top=side, bottom=side)


def generate_excel(analyses: list[dict], output_path: Path):
    """
    Generate an Excel workbook with one sheet per ticker.

    Each sheet contains:
      - Summary statistics table
      - Full price history with indicators
      - A line chart of closing prices
    """
    logger.info(f"Generating Excel report: {output_path}")

    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet

    hdr_font, hdr_fill, hdr_align = _xl_header_style()
    border = _xl_border()

    for result in analyses:
        ticker = result["ticker"]
        df     = result["df"].reset_index()

        ws = wb.create_sheet(title=ticker)
        ws.sheet_view.showGridLines = False

        # ── Summary block ──
        ws["A1"] = f"{ticker} — Financial Analysis Report"
        ws["A1"].font = Font(bold=True, size=14, color="1565C0")
        ws.merge_cells("A1:D1")

        ws["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        ws["A2"].font = Font(italic=True, color="757575")

        summary_rows = [
            ("Period", f"{result['period_start']} → {result['period_end']}"),
            ("Trading Days", result["trading_days"]),
            ("Current Price", f"${result['current_price']}"),
            ("Period High", f"${result['period_high']}"),
            ("Period Low", f"${result['period_low']}"),
            ("Total Return", f"{result['total_return_pct']}%"),
            ("Avg Daily Return", f"{result['avg_daily_return']}%"),
            ("Best Day", f"+{result['best_day_pct']}%"),
            ("Worst Day", f"{result['worst_day_pct']}%"),
            ("Volatility (ann.)", f"{result['volatility_ann']}%"),
            ("SMA 20", f"${result['sma_20']}"),
            ("SMA 50", f"${result['sma_50']}"),
            ("Signal", result["signal"]),
        ]

        start_row = 4
        for i, (label, value) in enumerate(summary_rows):
            row = start_row + i
            ws.cell(row=row, column=1, value=label).font = Font(bold=True)
            cell = ws.cell(row=row, column=2, value=value)

            # Highlight signal
            if label == "Signal":
                color = "1B5E20" if value == "BULLISH" else "B71C1C"
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor=color)

            ws.cell(row=row, column=1).border = border
            ws.cell(row=row, column=2).border = border

        # ── Price history table ──
        data_start_row = start_row + len(summary_rows) + 3
        headers = ["Date", "Open", "High", "Low", "Close", "Volume", "SMA_20", "SMA_50", "Daily_Return%"]

        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=data_start_row, column=col, value=header)
            cell.font = hdr_font
            cell.fill = hdr_fill
            cell.alignment = hdr_align
            cell.border = border

        date_col = df.columns[0]  # Index column after reset
        col_map = {
            "Date": date_col, "Open": "Open", "High": "High", "Low": "Low",
            "Close": "Close", "Volume": "Volume",
            "SMA_20": "SMA_20", "SMA_50": "SMA_50", "Daily_Return%": "Daily_Return"
        }

        for row_idx, (_, row_data) in enumerate(df.iterrows(), 1):
            for col_idx, header in enumerate(headers, 1):
                source_col = col_map[header]
                val = row_data.get(source_col, None)

                # Format date
                if header == "Date":
                    try:
                        val = pd.Timestamp(val).strftime("%Y-%m-%d")
                    except Exception:
                        pass

                # Round floats
                if isinstance(val, float):
                    val = round(val, 4)

                cell = ws.cell(row=data_start_row + row_idx, column=col_idx, value=val)
                cell.border = border

        # ── Chart ──
        chart = LineChart()
        chart.title = f"{ticker} Closing Price"
        chart.style = 10
        chart.y_axis.title = "Price (USD)"
        chart.x_axis.title = "Date"

        close_col = headers.index("Close") + 1
        data_rows = len(df) + 1  # +1 for header

        price_data = Reference(
            ws,
            min_col=close_col,
            max_col=close_col,
            min_row=data_start_row,
            max_row=data_start_row + data_rows
        )
        chart.add_data(price_data, titles_from_data=True)
        chart.width  = 20
        chart.height = 12

        ws.add_chart(chart, f"E{start_row}")

        # ── Column widths ──
        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 18
        for col in range(3, len(headers) + 1):
            ws.column_dimensions[get_column_letter(col)].width = 14

    wb.save(output_path)
    logger.info(f"Excel saved: {output_path}")


# ── CLI ───────────────────────────────────────────────────────────────────────

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Financial Report Generator",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python report.py --tickers AAPL TSLA MSFT --period 1y
  python report.py --tickers NVDA --period 6mo --format pdf
  python report.py --csv data/prices.csv --format excel
  python report.py --tickers AAPL TSLA --period 1y --format both
        """
    )

    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument("--tickers", nargs="+", metavar="TICKER",
                        help="Stock tickers to analyse e.g. AAPL TSLA")
    source.add_argument("--csv", metavar="PATH",
                        help="Path to CSV file with price data")

    parser.add_argument("--period", default="1y",
                        choices=["1mo", "3mo", "6mo", "1y", "2y", "5y"],
                        help="Time period for live data (default: 1y)")
    parser.add_argument("--format", default="both",
                        choices=["pdf", "excel", "both"],
                        help="Output format (default: both)")
    parser.add_argument("--output", default=None,
                        help="Output filename without extension (default: auto-generated)")

    return parser


def main():
    parser = build_parser()
    args = parser.parse_args()

    # Load data
    if args.tickers:
        tickers = [t.upper() for t in args.tickers]
        data = load_from_yfinance(tickers, args.period)
    else:
        data = load_from_csv(args.csv)

    if not data:
        logger.error("No data loaded. Exiting.")
        return

    # Run analysis
    analyses = []
    for ticker, df in data.items():
        try:
            result = analyse(ticker, df)
            analyses.append(result)
        except Exception as e:
            logger.error(f"[{ticker}] Analysis failed: {e}")

    if not analyses:
        logger.error("No analyses completed. Exiting.")
        return

    # Generate output filename
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    tickers_str = "_".join(a["ticker"] for a in analyses)
    base_name = args.output or f"{tickers_str}_{timestamp}"

    # Generate reports
    if args.format in ("pdf", "both"):
        pdf_path = OUTPUT_DIR / f"{base_name}.pdf"
        generate_pdf(analyses, pdf_path)
        print(f"\n PDF report saved: {pdf_path}")

    if args.format in ("excel", "both"):
        excel_path = OUTPUT_DIR / f"{base_name}.xlsx"
        generate_excel(analyses, excel_path)
        print(f" Excel report saved: {excel_path}")

    print(f"\n Report generated for: {', '.join(a['ticker'] for a in analyses)}")


if __name__ == "__main__":
    main()