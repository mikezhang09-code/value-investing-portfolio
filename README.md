# Global Value Investing Portfolio

**Graham · Buffett · Munger · Fisher Framework**

A 10-stock global value investing portfolio research project, with 10-year historical simulation (2015–2024), intrinsic value analysis, and interactive dashboard.

---

## Contents

| File | Description |
|------|-------------|
| `value-portfolio-report-2025.md` | Full investment research report — 10-year financial analysis, moat assessment, DCF valuations, and benchmark comparison for all 10 holdings |
| `value-portfolio-model.xlsx` | Excel financial model — 6 tabs: Portfolio Summary, 10-Year Financials, DCF Valuation, Portfolio Simulation, Forward Outlook, Assumptions & Sources |
| `portfolio-dashboard.html` | Interactive HTML dashboard — performance charts, holdings cards, valuation summary, forward outlook |
| `build_model.py` | Python script that generates the Excel model using openpyxl |

---

## Portfolio at a Glance

| Metric | Value |
|--------|-------|
| Strategy | Long-term value investing |
| Positions | 10 stocks (equal weight) |
| Markets | US, Hong Kong, China A-share, India, Singapore |
| Simulation period | 2015 – 2024 |
| Starting capital | $100,000 |
| Portfolio CAGR | ~14.8–17.1% |
| S&P 500 CAGR | 12.9% |
| Outperformance | ~+2–4pp annualised |

---

## The 10 Holdings

| # | Company | Ticker | Market | Moat | Signal |
|---|---------|--------|--------|------|--------|
| 1 | Apple Inc | AAPL | NASDAQ | Wide | MONITOR |
| 2 | Visa Inc | V | NYSE | Wide | MONITOR |
| 3 | Moody's Corporation | MCO | NYSE | Wide | MONITOR |
| 4 | Tencent Holdings | 0700.HK | HKEx | Wide | **BUY** |
| 5 | AIA Group | 1299.HK | HKEx | Wide | **BUY** |
| 6 | HK Exchanges & Clearing | 0388.HK | HKEx | Wide | ACCUMULATE |
| 7 | Kweichow Moutai | 600519 | SSE | Wide | **BUY** |
| 8 | HDFC Bank | HDFCBANK | NSE | Narrow→Wide | ACCUMULATE |
| 9 | Asian Paints | ASIANPAINT | NSE | Wide | MONITOR |
| 10 | DBS Group Holdings | D05 | SGX | Narrow→Wide | ACCUMULATE |

---

## Investment Framework

**Benjamin Graham** — Margin of safety, quantitative screens, balance sheet strength
**Warren Buffett** — Wonderful businesses at fair prices, owner earnings, moat quality
**Charlie Munger** — Mental models, inversion, circle of competence
**Philip Fisher** — 15-point checklist, scuttlebutt, management quality

---

## Disclaimer

This project is for informational and educational purposes only. It does not constitute personalised investment advice. All financial data is sourced from publicly available filings (SEC EDGAR, HKEx News, SSE/Cninfo, NSE/BSE, SGX). Past performance does not guarantee future results. Investors should conduct their own due diligence and consult a qualified financial advisor before making investment decisions.
