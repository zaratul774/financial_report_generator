# Financial Report Generator

A Python automation tool that generates professional financial analysis reports in PDF and Excel format. Accepts either live stock data from Yahoo Finance or a CSV file as input.

## Features

- **Dual data sources** — pull live data with yfinance or provide your own CSV file
- **PDF reports** — cover page, summary statistics table, price chart, and cumulative returns chart per ticker
- **Excel reports** — one sheet per ticker with summary stats, full price history with indicators, and an embedded line chart
- **Technical indicators** — SMA 20/50, daily returns, annualised volatility, cumulative returns
- **Bullish/bearish signal** — based on SMA 20/50 crossover
- **CLI interface** — no source code editing required
- **Test suite** — 20+ unit tests covering analysis logic and file generation

## Tech Stack

- **yfinance** — live market data
- **pandas** — data manipulation
- **matplotlib** — charting and PDF generation
- **openpyxl** — Excel workbook creation
- **pytest** — unit tests

## Installation

**1. Clone the repo**
```bash
git clone https://github.com/zaratul774/financial-report-generator
cd financial-report-generator
```

**2. Create a virtual environment**
```bash
python -m venv venv
source venv/bin/activate  # Windows: venv\Scripts\activate
```

**3. Install dependencies**
```bash
pip install -r requirements.txt
```

## Usage

**Generate both PDF and Excel from live data**
```bash
python report.py --tickers AAPL TSLA MSFT --period 1y
```

**PDF only**
```bash
python report.py --tickers NVDA --period 6mo --format pdf
```

**Excel only**
```bash
python report.py --tickers AAPL --period 6mo --format excel
```

**From a CSV file**
```bash
python report.py --csv data/prices.csv --format both
```

**Custom output filename**
```bash
python report.py --tickers AAPL TSLA --period 1y --output my_report
```

Reports are saved to the `reports/` folder automatically.

## CSV Format

The tool accepts two CSV formats:

**Long format** (one row per ticker per date):
```
Date,Ticker,Open,High,Low,Close,Volume
2024-01-01,AAPL,180.0,182.0,178.0,181.0,50000000
2024-01-01,TSLA,200.0,205.0,198.0,203.0,30000000
```

**Wide format** (one column per ticker, Close prices):
```
Date,AAPL,TSLA,MSFT
2024-01-01,181.0,203.0,375.0
2024-01-02,183.0,207.0,378.0
```

## Running Tests

```bash
pytest tests/ -v
```

## Project Structure

```
financial-report-generator/
├── report.py            # Main script — data loading, analysis, PDF/Excel generation
├── requirements.txt     # Dependencies
├── tests/
│   ├── __init__.py
│   └── test_report.py   # Unit tests
├── reports/             # Generated reports saved here (auto-created)
└── README.md
```

## License

MIT