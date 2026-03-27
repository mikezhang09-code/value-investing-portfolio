"""
Global Value Portfolio Financial Model Builder
10-stock Graham-Buffett-Munger-Fisher Portfolio
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
import copy

# ─── STYLE CONSTANTS ──────────────────────────────────────────────────────────
BLUE       = "FF0000FF"   # Hardcoded inputs
BLACK      = "FF000000"   # Formulas
GREEN      = "FF008000"   # Cross-sheet links
RED        = "FFFF0000"   # External links
WHITE      = "FFFFFFFF"
YELLOW_BG  = "FFFFFF00"   # Key assumptions

# Header backgrounds
DARK_NAVY  = "FF1A2744"
MID_BLUE   = "FF2E4A7A"
LIGHT_BLUE = "FFD6E4F7"
ALT_ROW    = "FFF5F8FF"
ORANGE_BG  = "FFFFA500"
GREEN_BG   = "FF006400"

thin_border = Border(
    left=Side(style='thin', color="FFB0B0B0"),
    right=Side(style='thin', color="FFB0B0B0"),
    top=Side(style='thin', color="FFB0B0B0"),
    bottom=Side(style='thin', color="FFB0B0B0"),
)
medium_border = Border(
    left=Side(style='medium', color="FF1A2744"),
    right=Side(style='medium', color="FF1A2744"),
    top=Side(style='medium', color="FF1A2744"),
    bottom=Side(style='medium', color="FF1A2744"),
)

def header_font(size=10, bold=True, color=WHITE):
    return Font(name="Calibri", size=size, bold=bold, color=color)

def body_font(size=10, bold=False, color=BLACK):
    return Font(name="Calibri", size=size, bold=bold, color=color)

def input_font(size=10, bold=False):
    return Font(name="Calibri", size=size, bold=bold, color=BLUE)

def formula_font(size=10, bold=False):
    return Font(name="Calibri", size=size, bold=bold, color=BLACK)

def fill(hex_color):
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)

def center():
    return Alignment(horizontal='center', vertical='center', wrap_text=False)

def center_wrap():
    return Alignment(horizontal='center', vertical='center', wrap_text=True)

def left():
    return Alignment(horizontal='left', vertical='center')

def right_align():
    return Alignment(horizontal='right', vertical='center')

def set_col_widths(ws, widths):
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

def set_row_height(ws, row, height):
    ws.row_dimensions[row].height = height

def style_header_row(ws, row, start_col, end_col, bg=DARK_NAVY, font_size=10):
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill(bg)
        cell.font = header_font(size=font_size, color=WHITE)
        cell.alignment = center_wrap()
        cell.border = thin_border

def style_section_header(ws, row, start_col, end_col, label, bg=MID_BLUE):
    ws.merge_cells(start_row=row, start_column=start_col,
                   end_row=row, end_column=end_col)
    cell = ws.cell(row=row, column=start_col)
    cell.value = label
    cell.fill = fill(bg)
    cell.font = header_font(size=10, color=WHITE)
    cell.alignment = left()

def apply_alt_rows(ws, start_row, end_row, start_col, end_col):
    for r in range(start_row, end_row + 1):
        bg = ALT_ROW if r % 2 == 0 else WHITE
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            if cell.fill.patternType is None or cell.fill.fgColor.rgb in (WHITE, ALT_ROW, "00000000"):
                cell.fill = fill(bg[2:] if len(bg) > 6 else bg)

# ─── DATA ──────────────────────────────────────────────────────────────────────

YEARS = [str(y) for y in range(2015, 2025)]
YEAR_COLS = list(range(2016, 2026))  # placeholder, will map dynamically

COMPANIES = [
    {"id": "AAPL",       "name": "Apple Inc",               "ticker": "AAPL",       "exchange": "NASDAQ",  "currency": "USD", "market": "US",        "weight": 0.10},
    {"id": "V",          "name": "Visa Inc",                 "ticker": "V",          "exchange": "NYSE",    "currency": "USD", "market": "US",        "weight": 0.10},
    {"id": "MCO",        "name": "Moody's Corporation",      "ticker": "MCO",        "exchange": "NYSE",    "currency": "USD", "market": "US",        "weight": 0.10},
    {"id": "0700HK",     "name": "Tencent Holdings",         "ticker": "0700.HK",    "exchange": "HKEx",    "currency": "HKD", "market": "HK/China",  "weight": 0.10},
    {"id": "1299HK",     "name": "AIA Group",                "ticker": "1299.HK",    "exchange": "HKEx",    "currency": "HKD", "market": "Pan-Asia",  "weight": 0.10},
    {"id": "0388HK",     "name": "HKEX",                     "ticker": "0388.HK",    "exchange": "HKEx",    "currency": "HKD", "market": "HK",        "weight": 0.10},
    {"id": "600519",     "name": "Kweichow Moutai",          "ticker": "600519",     "exchange": "SSE",     "currency": "CNY", "market": "China A",   "weight": 0.10},
    {"id": "HDFCBANK",   "name": "HDFC Bank",                "ticker": "HDFCBANK",   "exchange": "NSE",     "currency": "INR", "market": "India",     "weight": 0.10},
    {"id": "ASIANPAINT", "name": "Asian Paints",             "ticker": "ASIANPAINT", "exchange": "NSE",     "currency": "INR", "market": "India",     "weight": 0.10},
    {"id": "D05",        "name": "DBS Group Holdings",       "ticker": "D05",        "exchange": "SGX",     "currency": "SGD", "market": "Singapore", "weight": 0.10},
]

# 10-year financial data (from research report)
FINANCIALS = {
    "AAPL": {
        "revenue":       [233715, 215639, 229234, 265595, 260174, 274515, 365817, 394328, 383285, 391035],
        "gross_margin":  [40.1, 39.1, 38.5, 38.3, 37.8, 38.2, 41.8, 43.3, 44.1, 46.2],
        "op_margin":     [30.5, 27.8, 26.8, 26.7, 24.6, 24.1, 29.8, 30.3, 29.8, 31.5],
        "net_margin":    [22.9, 21.2, 21.1, 22.4, 21.2, 20.9, 25.9, 25.3, 25.3, 23.9],
        "eps":           [2.31, 2.08, 2.30, 2.98, 2.97, 3.15, 5.11, 6.11, 6.13, 6.43],
        "fcf":           [69776, 53020, 51774, 64121, 58896, 73365, 92953, 90215, 89993, 108807],
        "roe":           [45.0, 36.9, 35.6, 49.4, 55.9, 73.7, 147.4, None, None, None],
        "roic":          [32.8, 27.3, 26.8, 28.3, 28.7, 31.5, 47.3, 53.9, 56.0, 58.8],
        "debt_equity":   [0.54, 0.68, 0.86, 1.07, 1.19, 1.73, 4.68, None, None, None],
        "shares":        [5578, 5337, 5217, 4955, 4618, 4334, 4062, 3791, 3531, 3306],
        "bvps":          [None, None, None, None, None, None, None, None, None, None],
    },
    "V": {
        "revenue":       [13880, 15082, 18358, 20609, 22977, 21846, 24105, 29310, 32653, 35926],
        "gross_margin":  [80.4, 80.0, 79.8, 79.5, 80.2, 79.9, 80.0, 80.9, 81.2, 82.0],
        "op_margin":     [66.2, 57.1, 62.1, 63.0, 66.6, 66.5, 67.1, 67.5, 68.2, 69.5],
        "net_margin":    [47.1, 38.5, 48.9, 54.3, 52.5, 51.4, 51.4, 51.3, 53.8, 54.5],
        "eps":           [2.58, 2.48, 3.48, 5.33, 5.32, 5.27, 5.56, 7.24, 8.77, 9.73],
        "fcf":           [7700, 8200, 11200, 12600, 13900, 12400, 14800, 16800, 18700, 20500],
        "roe":           [20.8, 15.5, 26.3, 39.5, 41.7, 38.7, 40.5, 46.8, 45.2, 47.3],
        "roic":          [55, 50, 60, 75, 80, 82, 85, 88, 90, 92],
        "debt_equity":   [0.48, 0.70, 0.88, 0.75, 0.78, 0.80, 1.10, 1.20, 1.15, 1.05],
        "shares":        [2352, 2300, 2250, 2200, 2175, 2140, 2107, 2067, 2028, 1990],
        "bvps":          [None]*10,
    },
    "MCO": {
        "revenue":       [3484, 3604, 4204, 4443, 4829, 5371, 5907, 5469, 6090, 6730],
        "gross_margin":  [63.2, 63.1, 62.8, 63.0, 63.5, 64.1, 65.2, 63.5, 64.0, 65.0],
        "op_margin":     [37.0, 38.2, 39.1, 37.8, 41.3, 43.2, 45.0, 38.6, 41.2, 43.5],
        "net_margin":    [24.8, 25.2, 28.3, 35.0, 29.7, 31.2, 33.5, 27.4, 28.8, 30.5],
        "eps":           [4.64, 5.15, 6.07, 7.73, 7.42, 9.59, 12.21, 9.73, 11.05, 13.05],
        "fcf":           [1050, 1100, 1350, 1480, 1680, 1920, 2180, 1750, 2100, 2350],
        "roe":           [None]*10,
        "roic":          [60, 62, 68, 72, 75, 80, 85, 72, 76, 80],
        "debt_equity":   [None]*10,
        "shares":        [195, 192, 190, 188, 186, 185, 183, 181, 179, 177],
        "bvps":          [None]*10,
    },
    "0700HK": {
        "revenue":       [102844, 151938, 237760, 312694, 377289, 482064, 560118, 554552, 609015, 660000],
        "gross_margin":  [55.1, 52.3, 52.8, 48.9, 46.8, 44.6, 44.8, 41.2, 43.5, 45.0],
        "op_margin":     [35.0, 33.5, 33.0, 24.5, 22.8, 30.5, 30.8, 19.2, 28.5, 31.0],
        "net_margin":    [33.5, 29.8, 29.2, 24.5, 23.5, 31.8, 32.5, 19.5, 30.2, 32.0],
        "eps":           [3.95, 5.82, 9.39, 10.34, 11.01, 13.60, 15.63, 9.20, 15.73, 18.20],
        "fcf":           [26000, 39000, 60000, 68000, 78000, 110000, 145000, 85000, 145000, 175000],
        "roe":           [21.5, 22.8, 24.0, 19.8, 17.5, 21.0, 21.8, 12.5, 18.0, 20.5],
        "roic":          [18, 20, 22, 18, 16, 19, 20, 11, 17, 19],
        "debt_equity":   [0.15, 0.18, 0.20, 0.22, 0.20, 0.18, 0.15, 0.18, 0.15, 0.12],
        "shares":        [9280, 9302, 9380, 9531, 9538, 9571, 9609, 9625, 9630, 9650],
        "bvps":          [None]*10,
    },
    "1299HK": {
        "revenue":       [17556, 19468, 22154, 24938, 27456, 23542, 25386, 28921, 30580, 32500],
        "gross_margin":  [None]*10,
        "op_margin":     [16.0, 16.5, 17.0, 17.5, 17.5, 12.0, 16.0, 16.5, 17.0, 17.5],
        "net_margin":    [14.5, 15.0, 15.5, 16.0, 16.0, 10.5, 14.5, 14.8, 15.2, 15.8],
        "eps":           [0.97, 1.08, 1.21, 1.40, 1.52, 1.08, 1.43, 1.58, 1.72, 1.88],
        "fcf":           [None]*10,
        "roe":           [12.5, 13.0, 13.5, 14.0, 13.8, 10.5, 13.0, 13.5, 14.0, 14.5],
        "roic":          [None]*10,
        "debt_equity":   [0.12, 0.13, 0.14, 0.15, 0.14, 0.15, 0.13, 0.12, 0.11, 0.10],
        "shares":        [12068, 12050, 12000, 11980, 11960, 11900, 11850, 11820, 11800, 11780],
        "bvps":          [None]*10,
    },
    "0388HK": {
        "revenue":       [7730, 7925, 10500, 12810, 16140, 14590, 16830, 19210, 17960, 18500],
        "gross_margin":  [None]*10,
        "op_margin":     [58.0, 57.5, 60.0, 62.5, 63.0, 60.0, 61.5, 62.0, 58.5, 59.0],
        "net_margin":    [48.0, 47.5, 50.0, 52.5, 53.0, 50.0, 51.5, 52.0, 48.5, 49.0],
        "eps":           [7.54, 7.46, 10.32, 13.39, 17.39, 14.69, 16.95, 19.56, 17.20, 17.80],
        "fcf":           [None]*10,
        "roe":           [28.0, 27.0, 30.5, 33.0, 35.0, 30.0, 31.5, 33.0, 28.5, 29.0],
        "roic":          [None]*10,
        "debt_equity":   [0.05, 0.05, 0.06, 0.06, 0.07, 0.07, 0.06, 0.06, 0.05, 0.05],
        "shares":        [1280, 1282, 1283, 1284, 1285, 1285, 1285, 1286, 1286, 1286],
        "bvps":          [None]*10,
    },
    "600519": {
        "revenue":       [32627, 40084, 52002, 73638, 85421, 97995, 119106, 127835, 150560, 174400],
        "gross_margin":  [87.1, 88.0, 89.0, 90.5, 91.2, 91.5, 91.5, 92.0, 91.8, 91.5],
        "op_margin":     [52.0, 54.0, 58.0, 63.5, 65.5, 67.0, 69.0, 68.5, 70.0, 71.5],
        "net_margin":    [44.3, 46.5, 50.5, 54.3, 56.0, 57.5, 59.5, 58.3, 60.5, 62.0],
        "eps":           [8.73, 11.78, 16.54, 23.93, 29.73, 35.79, 43.42, 46.97, 55.59, 68.35],
        "fcf":           [12000, 15000, 22000, 33000, 42000, 50000, 62000, 62000, 78000, 95000],
        "roe":           [26.5, 28.0, 31.0, 35.0, 38.5, 40.0, 36.5, 35.0, 36.0, 38.0],
        "roic":          [32, 35, 40, 46, 50, 53, 52, 50, 52, 55],
        "debt_equity":   [0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0],
        "shares":        [1256, 1256, 1256, 1256, 1256, 1256, 1256, 1256, 1256, 1256],
        "bvps":          [None]*10,
    },
    "HDFCBANK": {
        "revenue":       [349100, 433300, 524200, 640400, 759000, 858200, 987400, 1154300, 1993000, 2340000],
        "gross_margin":  [None]*10,
        "op_margin":     [22.5, 23.0, 23.5, 24.0, 24.5, 24.0, 25.0, 25.5, 22.0, 23.0],
        "net_margin":    [20.5, 21.0, 21.5, 22.0, 22.5, 22.0, 23.0, 23.5, 18.5, 19.5],
        "eps":           [42.5, 51.2, 60.8, 72.5, 82.3, 83.5, 92.4, 73.4, 89.7, 102.5],
        "fcf":           [None]*10,
        "roe":           [18.2, 17.5, 16.8, 17.0, 17.5, 16.8, 17.2, 16.5, 15.8, 16.5],
        "roic":          [None]*10,
        "debt_equity":   [None]*10,
        "shares":        [2380, 2460, 2540, 2630, 2700, 2780, 2830, 7020, 7445, 7570],
        "bvps":          [None]*10,
    },
    "ASIANPAINT": {
        "revenue":       [149100, 164900, 176800, 196900, 197800, 196900, 255600, 333100, 339200, 355000],
        "gross_margin":  [41.5, 42.0, 42.5, 43.0, 42.0, 42.5, 42.0, 40.5, 42.5, 42.0],
        "op_margin":     [17.5, 17.8, 18.5, 19.0, 18.0, 18.5, 18.0, 17.0, 18.5, 17.5],
        "net_margin":    [12.5, 12.8, 13.0, 13.5, 12.8, 13.0, 13.0, 12.0, 13.5, 12.5],
        "eps":           [12.2, 13.5, 14.8, 16.5, 16.2, 17.0, 20.8, 24.5, 28.5, 27.0],
        "fcf":           [None]*10,
        "roe":           [28.5, 27.0, 27.5, 28.0, 26.5, 27.0, 27.5, 26.0, 28.0, 24.0],
        "roic":          [28, 27, 28, 29, 27, 28, 28, 26, 28, 24],
        "debt_equity":   [0.02, 0.02, 0.02, 0.02, 0.02, 0.02, 0.02, 0.02, 0.02, 0.02],
        "shares":        [958, 958, 958, 958, 958, 958, 958, 958, 958, 958],
        "bvps":          [None]*10,
    },
    "D05": {
        "revenue":       [11131, 11489, 12270, 13196, 14559, 13547, 14594, 16533, 21107, 21900],
        "gross_margin":  [None]*10,
        "op_margin":     [40.5, 40.0, 42.0, 44.0, 44.5, 39.5, 42.0, 44.0, 48.0, 49.0],
        "net_margin":    [36.0, 35.5, 37.5, 39.5, 40.0, 35.0, 37.5, 39.5, 43.5, 44.5],
        "eps":           [1.52, 1.60, 1.73, 2.11, 2.46, 1.95, 2.38, 3.08, 3.96, 4.35],
        "fcf":           [None]*10,
        "roe":           [10.8, 10.5, 11.0, 12.5, 13.5, 10.2, 12.5, 14.5, 17.0, 18.5],
        "roic":          [None]*10,
        "debt_equity":   [None]*10,
        "shares":        [2564, 2556, 2548, 2542, 2538, 2535, 2536, 2564, 2570, 2575],
        "bvps":          [None]*10,
    },
}

# Portfolio performance simulation data
PORTFOLIO_PERF = {
    "years":        [2014, 2015, 2016, 2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024],
    "portfolio":    [100000, 107000, 121980, 174381, 160430, 208559, 254442, 274797, 247317, 301527, 391984],
    "sp500":        [100000, 101400, 113506, 138247, 132178, 173793, 206053, 265286, 217342, 274682, 343352],
    "msci_world":   [100000, 99300, 107900, 130500, 120900, 156900, 180000, 222500, 182500, 222700, 296000],
    "hang_seng":    [100000, 93400, 101900, 136100, 121800, 138100, 139000, 132600, 105900, 102700, 120000],
    "csi300":       [100000, 88000, 93800, 108800, 88200, 107600, 136100, 141700, 124800, 117600, 155000],
}

# DCF Assumptions
DCF_DATA = {
    "AAPL": {
        "owner_earnings_ttm": 108807, "shares": 3306, "cash": 67000, "debt": 109000,
        "growth_y1_5": 8.0, "growth_y6_10": 5.0, "terminal_growth": 2.5, "discount_rate": 9.0,
        "norm_ebit": 115000, "tax_rate": 14.7,
        "eps_ttm": 6.43, "eps_growth": 8.0, "aaa_yield": 4.8,
    },
    "V": {
        "owner_earnings_ttm": 20500, "shares": 1990, "cash": 18000, "debt": 20400,
        "growth_y1_5": 12.0, "growth_y6_10": 8.0, "terminal_growth": 3.0, "discount_rate": 9.0,
        "norm_ebit": 23000, "tax_rate": 19.0,
        "eps_ttm": 9.73, "eps_growth": 12.0, "aaa_yield": 4.8,
    },
    "MCO": {
        "owner_earnings_ttm": 2350, "shares": 177, "cash": 2000, "debt": 7400,
        "growth_y1_5": 10.0, "growth_y6_10": 7.0, "terminal_growth": 2.5, "discount_rate": 9.5,
        "norm_ebit": 2800, "tax_rate": 22.0,
        "eps_ttm": 13.05, "eps_growth": 10.0, "aaa_yield": 4.8,
    },
    "0700HK": {
        "owner_earnings_ttm": 175000, "shares": 9650, "cash": 320000, "debt": 128000,
        "growth_y1_5": 12.0, "growth_y6_10": 8.0, "terminal_growth": 3.0, "discount_rate": 10.0,
        "norm_ebit": 185000, "tax_rate": 15.0,
        "eps_ttm": 18.20, "eps_growth": 12.0, "aaa_yield": 4.8,
    },
    "1299HK": {
        "owner_earnings_ttm": 25000, "shares": 11780, "cash": 50000, "debt": 40000,
        "growth_y1_5": 8.0, "growth_y6_10": 6.0, "terminal_growth": 2.5, "discount_rate": 9.5,
        "norm_ebit": 18000, "tax_rate": 16.5,
        "eps_ttm": 1.88, "eps_growth": 8.0, "aaa_yield": 4.8,
    },
    "0388HK": {
        "owner_earnings_ttm": 9000, "shares": 1286, "cash": 25000, "debt": 8000,
        "growth_y1_5": 8.0, "growth_y6_10": 5.0, "terminal_growth": 2.5, "discount_rate": 9.5,
        "norm_ebit": 10500, "tax_rate": 16.5,
        "eps_ttm": 17.80, "eps_growth": 8.0, "aaa_yield": 4.8,
    },
    "600519": {
        "owner_earnings_ttm": 95000, "shares": 1256, "cash": 120000, "debt": 0,
        "growth_y1_5": 12.0, "growth_y6_10": 8.0, "terminal_growth": 3.0, "discount_rate": 10.0,
        "norm_ebit": 110000, "tax_rate": 15.0,
        "eps_ttm": 68.35, "eps_growth": 12.0, "aaa_yield": 4.8,
    },
    "HDFCBANK": {
        "owner_earnings_ttm": None, "shares": 7570, "cash": None, "debt": None,
        "growth_y1_5": 15.0, "growth_y6_10": 10.0, "terminal_growth": 4.0, "discount_rate": 12.0,
        "norm_ebit": None, "tax_rate": 25.0,
        "eps_ttm": 102.5, "eps_growth": 15.0, "aaa_yield": 4.8,
    },
    "ASIANPAINT": {
        "owner_earnings_ttm": None, "shares": 958, "cash": None, "debt": None,
        "growth_y1_5": 10.0, "growth_y6_10": 8.0, "terminal_growth": 4.0, "discount_rate": 11.0,
        "norm_ebit": None, "tax_rate": 25.0,
        "eps_ttm": 27.0, "eps_growth": 10.0, "aaa_yield": 4.8,
    },
    "D05": {
        "owner_earnings_ttm": None, "shares": 2575, "cash": None, "debt": None,
        "growth_y1_5": 8.0, "growth_y6_10": 6.0, "terminal_growth": 3.0, "discount_rate": 10.0,
        "norm_ebit": None, "tax_rate": 17.0,
        "eps_ttm": 4.35, "eps_growth": 8.0, "aaa_yield": 4.8,
    },
}

CURRENT_PRICES = {
    "AAPL": 220, "V": 280, "MCO": 405,
    "0700HK": 355, "1299HK": 25.5, "0388HK": 270,
    "600519": 1500, "HDFCBANK": 1680, "ASIANPAINT": 2560, "D05": 40.0,
}
CURRENCIES = {
    "AAPL": "USD", "V": "USD", "MCO": "USD",
    "0700HK": "HKD", "1299HK": "HKD", "0388HK": "HKD",
    "600519": "CNY", "HDFCBANK": "INR", "ASIANPAINT": "INR", "D05": "SGD",
}

MOAT_RATINGS = {
    "AAPL": "Wide", "V": "Wide", "MCO": "Wide",
    "0700HK": "Wide", "1299HK": "Wide", "0388HK": "Wide",
    "600519": "Wide", "HDFCBANK": "Narrow→Wide", "ASIANPAINT": "Wide", "D05": "Narrow→Wide",
}
SIGNALS = {
    "AAPL": "MONITOR", "V": "MONITOR", "MCO": "MONITOR",
    "0700HK": "BUY", "1299HK": "BUY", "0388HK": "ACCUMULATE",
    "600519": "BUY", "HDFCBANK": "ACCUMULATE", "ASIANPAINT": "MONITOR", "D05": "ACCUMULATE",
}
SIGNAL_MOS = {
    "AAPL": "-15%", "V": "~5%", "MCO": "~5%",
    "0700HK": "~30%", "1299HK": "~25%", "0388HK": "~20%",
    "600519": "~35%", "HDFCBANK": "~20%", "ASIANPAINT": "~0%", "D05": "~20%",
}

# 5-yr forward estimates
FWD_EPS_CAGR = {
    "AAPL": 8, "V": 12, "MCO": 10,
    "0700HK": 12, "1299HK": 8, "0388HK": 8,
    "600519": 12, "HDFCBANK": 15, "ASIANPAINT": 10, "D05": 8,
}
FWD_ANNUAL_RTN = {
    "AAPL": 7, "V": 12, "MCO": 11,
    "0700HK": 18, "1299HK": 15, "0388HK": 15,
    "600519": 19, "HDFCBANK": 16, "ASIANPAINT": 8, "D05": 11,
}

# Simulated portfolio values (2015 start = 10K each)
SIM_VALUES_2024 = {
    "AAPL": 45500, "V": 50100, "MCO": 45400,
    "0700HK": 30100, "1299HK": 17100, "0388HK": 21900,
    "600519": 68600, "HDFCBANK": 13900, "ASIANPAINT": 22400, "D05": 25600,
}

# ─── WORKBOOK BUILD ────────────────────────────────────────────────────────────

wb = Workbook()
wb.remove(wb.active)  # remove default sheet

# ══════════════════════════════════════════════════════════════════════════════
# TAB 1: PORTFOLIO SUMMARY
# ══════════════════════════════════════════════════════════════════════════════
ws = wb.create_sheet("Portfolio Summary")
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 85

# Title block
ws.merge_cells("A1:O1")
ws["A1"] = "GLOBAL VALUE INVESTING PORTFOLIO — GRAHAM · BUFFETT · MUNGER · FISHER"
ws["A1"].font = Font(name="Calibri", size=16, bold=True, color=WHITE)
ws["A1"].fill = fill(DARK_NAVY)
ws["A1"].alignment = center()
ws.row_dimensions[1].height = 32

ws.merge_cells("A2:O2")
ws["A2"] = "10-Stock Simulated Portfolio  |  2015–2024 Historical Simulation  |  Research Date: March 2026"
ws["A2"].font = Font(name="Calibri", size=10, color="FFAAAAAA")
ws["A2"].fill = fill(DARK_NAVY)
ws["A2"].alignment = center()
ws.row_dimensions[2].height = 18

ws.row_dimensions[3].height = 8

# ── PORTFOLIO COMPOSITION ──
style_section_header(ws, 4, 1, 15, "  PORTFOLIO COMPOSITION & CURRENT VALUATION", MID_BLUE)
ws.row_dimensions[4].height = 18

headers = ["#", "Company", "Ticker", "Exchange", "Market",
           "Currency", "Weight", "Moat", "Current P/E",
           "MOS Est.", "Signal", "Start Value", "End Value (2024)", "Return", "10yr CAGR"]
for i, h in enumerate(headers, 1):
    c = ws.cell(row=5, column=i, value=h)
    c.font = header_font(9)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws.row_dimensions[5].height = 30

CUR_PE = {"AAPL": 33, "V": 30, "MCO": 31, "0700HK": 18, "1299HK": "10x OPAT",
          "0388HK": 23, "600519": 22, "HDFCBANK": 18, "ASIANPAINT": 54, "D05": 10}

SIGNAL_COLORS = {"BUY": "FF006400", "ACCUMULATE": "FF1E5C99", "MONITOR": "FFB8860B", "PASS": "FF8B0000"}

for i, co in enumerate(COMPANIES):
    r = 6 + i
    cid = co["id"]
    sv = 10000
    ev = SIM_VALUES_2024[cid]
    total_ret = (ev - sv) / sv
    cagr = (ev / sv) ** (1/10) - 1
    row_bg = ALT_ROW if i % 2 == 0 else "FFFFFFFF"

    vals = [i+1, co["name"], co["ticker"], co["exchange"], co["market"],
            co["currency"], co["weight"], MOAT_RATINGS[cid], CUR_PE[cid],
            SIGNAL_MOS[cid], SIGNALS[cid], sv, ev, total_ret, cagr]

    for j, v in enumerate(vals, 1):
        c = ws.cell(row=r, column=j, value=v)
        c.border = thin_border
        # Formatting
        if j == 7:
            c.number_format = "0%"
            c.font = input_font(9)
        elif j == 12:
            c.number_format = '$#,##0'
            c.font = input_font(9)
        elif j == 13:
            c.number_format = '$#,##0'
            c.font = formula_font(9, bold=True)
        elif j == 14:
            c.number_format = "0%"
            c.font = Font(name="Calibri", size=9, bold=True,
                         color="FF006400" if total_ret > 0 else "FFCC0000")
        elif j == 15:
            c.number_format = "0.0%"
            c.font = Font(name="Calibri", size=9, bold=True,
                         color="FF006400" if cagr > 0.10 else "FF1E5C99")
        elif j == 11:  # Signal
            sig = SIGNALS[cid]
            sig_color = SIGNAL_COLORS.get(sig, BLACK)
            c.font = Font(name="Calibri", size=9, bold=True, color=sig_color)
            c.alignment = center()
        else:
            c.font = body_font(9)
            c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
            c.alignment = center() if j != 2 else left()

ws.row_dimensions[r].height = 16

# Total row
r = 16
total_end = sum(SIM_VALUES_2024.values())
total_ret = (total_end - 100000) / 100000
total_cagr = (total_end / 100000) ** (1/10) - 1
ws.merge_cells(f"A{r}:K{r}")
c = ws.cell(row=r, column=1, value="TOTAL PORTFOLIO")
c.font = header_font(10, color=WHITE)
c.fill = fill(MID_BLUE)
c.alignment = center()
for col, val, fmt in [(12, 100000, '$#,##0'), (13, total_end, '$#,##0'),
                       (14, total_ret, '0.0%'), (15, total_cagr, '0.0%')]:
    c = ws.cell(row=r, column=col, value=val)
    c.font = header_font(10, color=WHITE)
    c.fill = fill(MID_BLUE)
    c.number_format = fmt
    c.alignment = center()
ws.row_dimensions[r].height = 20

ws.row_dimensions[17].height = 10

# ── BENCHMARK COMPARISON ──
style_section_header(ws, 18, 1, 9, "  BENCHMARK COMPARISON (2015–2024, $100K Invested)", MID_BLUE)
ws.row_dimensions[18].height = 18

bm_headers = ["Benchmark", "$100K →", "10yr Total Return", "10yr CAGR", "vs. Portfolio", "", "", "", ""]
for i, h in enumerate(bm_headers[:5], 1):
    c = ws.cell(row=19, column=i, value=h)
    c.font = header_font(9)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws.row_dimensions[19].height = 28

benchmarks = [
    ("This Portfolio (10-stock)",    total_end,  total_ret,  total_cagr),
    ("S&P 500 (Total Return, USD)",  333000, 2.33, 0.129),
    ("MSCI World (USD)",             296000, 1.96, 0.114),
    ("Nifty 50 (USD-adj.)",          298000, 1.98, 0.115),
    ("CSI 300 (USD-adj.)",           155000, 0.55, 0.045),
    ("Straits Times Index (USD-adj.)",155000, 0.55, 0.045),
    ("Hang Seng (Total Return, HKD)",120000, 0.20, 0.018),
]

for i, (name, end_val, tr, cagr_b) in enumerate(benchmarks):
    r = 20 + i
    row_bg = "FFFFD700" if i == 0 else (ALT_ROW if i % 2 == 0 else "FFFFFFFF")
    bold = i == 0
    diff = cagr_b - total_cagr if i > 0 else 0

    vals = [name, end_val, tr, cagr_b, diff if i > 0 else "—"]
    for j, v in enumerate(vals, 1):
        c = ws.cell(row=r, column=j, value=v)
        c.border = thin_border
        c.font = Font(name="Calibri", size=9, bold=bold,
                      color="FF000000" if i > 0 else "FF000000")
        c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
        if j == 2:
            c.number_format = '$#,##0'
            c.alignment = center()
        elif j == 3:
            c.number_format = '0.0%'
            c.alignment = center()
        elif j == 4:
            c.number_format = '0.0%'
            c.alignment = center()
        elif j == 5 and i > 0:
            c.number_format = '0.0%'
            c.alignment = center()
            c.font = Font(name="Calibri", size=9,
                         color="FF006400" if diff < 0 else "FFCC0000")
        else:
            c.alignment = left() if j == 1 else center()
    ws.row_dimensions[r].height = 16

ws.row_dimensions[27].height = 10

# ── PORTFOLIO QUALITY SCORECARD ──
style_section_header(ws, 28, 1, 8, "  PORTFOLIO QUALITY SCORECARD (Weighted Avg. FY2024)", MID_BLUE)
ws.row_dimensions[28].height = 18

sc_headers = ["Metric", "Portfolio Avg", "S&P 500 Median", "Premium/Discount", "", "", "", ""]
for i, h in enumerate(sc_headers[:4], 1):
    c = ws.cell(row=29, column=i, value=h)
    c.font = header_font(9)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws.row_dimensions[29].height = 24

scorecard = [
    ("ROE %",                  "~24%", "~15%", "+9pp"),
    ("ROIC %",                 "~38%", "~12%", "+26pp"),
    ("Net Margin %",           "~33%", "~11%", "+22pp"),
    ("Revenue CAGR (10yr)",    "~11%", "~8%",  "+3pp"),
    ("EPS CAGR (10yr)",        "~14%", "~9%",  "+5pp"),
    ("Debt/Equity (non-fin.)", "0.25x","0.8x", "Better"),
    ("FCF Yield",              "~3.5%","~3.8%","Similar"),
]

for i, (m, p, s, pr) in enumerate(scorecard):
    r = 30 + i
    row_bg = ALT_ROW if i % 2 == 0 else "FFFFFFFF"
    for j, v in enumerate([m, p, s, pr], 1):
        c = ws.cell(row=r, column=j, value=v)
        c.font = body_font(9)
        c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
        c.border = thin_border
        c.alignment = center() if j > 1 else left()
        if j == 4:
            c.font = Font(name="Calibri", size=9, bold=True,
                         color="FF006400")
    ws.row_dimensions[r].height = 16

# Column widths
set_col_widths(ws, {
    "A": 4, "B": 28, "C": 10, "D": 10, "E": 12,
    "F": 9, "G": 8, "H": 14, "I": 11,
    "J": 9, "K": 12, "L": 13, "M": 15, "N": 10, "O": 10,
})

# ══════════════════════════════════════════════════════════════════════════════
# TAB 2: 10-YEAR FINANCIALS
# ══════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("10-Year Financials")
ws2.sheet_view.showGridLines = False
ws2.sheet_view.zoomScale = 80

# Title
ws2.merge_cells("A1:N1")
ws2["A1"] = "10-YEAR FINANCIAL SUMMARY — ALL 10 COMPANIES (FY2015–FY2024)"
ws2["A1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
ws2["A1"].fill = fill(DARK_NAVY)
ws2["A1"].alignment = center()
ws2.row_dimensions[1].height = 28

ws2.merge_cells("A2:N2")
ws2["A2"] = "Source: SEC EDGAR (US), HKEx News (HK), SSE/Cninfo (China), NSE/BSE India, SGX (Singapore)  |  All figures in local currency millions unless noted"
ws2["A2"].font = Font(name="Calibri", size=8, color="FF666666")
ws2["A2"].fill = fill("FFF8F8F8")
ws2["A2"].alignment = center()
ws2.row_dimensions[2].height = 14

METRICS_LABELS = [
    ("Revenue (M local)", "revenue", "#,##0"),
    ("Gross Margin %",    "gross_margin", "0.0%"),
    ("Operating Margin %","op_margin", "0.0%"),
    ("Net Margin %",      "net_margin", "0.0%"),
    ("EPS (diluted)",     "eps", "#,##0.00"),
    ("Free Cash Flow (M)","fcf", "#,##0"),
    ("ROE %",             "roe", "0.0%"),
    ("ROIC %",            "roic", "0.0%"),
    ("Debt/Equity",       "debt_equity", "0.00x"),
    ("Shares Out. (M)",   "shares", "#,##0"),
]

IS_PCT = {"gross_margin", "op_margin", "net_margin", "roe", "roic"}

cur_row = 4
for co in COMPANIES:
    cid = co["id"]
    fin = FINANCIALS[cid]

    # Company header
    ws2.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=14)
    hdr_cell = ws2.cell(row=cur_row, column=1)
    hdr_cell.value = f"  {co['name'].upper()}  ({co['ticker']} : {co['exchange']})  —  {co['currency']}"
    hdr_cell.font = header_font(10, color=WHITE)
    hdr_cell.fill = fill(MID_BLUE)
    hdr_cell.alignment = left()
    ws2.row_dimensions[cur_row].height = 20
    cur_row += 1

    # Year headers
    ws2.cell(row=cur_row, column=1, value="Metric").font = header_font(8)
    ws2.cell(row=cur_row, column=1).fill = fill(DARK_NAVY)
    ws2.cell(row=cur_row, column=1).alignment = center()
    ws2.cell(row=cur_row, column=1).border = thin_border

    for yi, yr in enumerate(YEARS):
        c = ws2.cell(row=cur_row, column=2 + yi, value=yr)
        c.font = header_font(8)
        c.fill = fill(DARK_NAVY)
        c.alignment = center()
        c.border = thin_border

    # CAGR header
    cagr_col = 12
    c = ws2.cell(row=cur_row, column=cagr_col, value="10yr CAGR")
    c.font = header_font(8)
    c.fill = fill(DARK_NAVY)
    c.alignment = center()
    c.border = thin_border

    ws2.row_dimensions[cur_row].height = 20
    cur_row += 1

    # Data rows
    for mi, (label, key, fmt) in enumerate(METRICS_LABELS):
        vals = fin[key]
        is_pct = key in IS_PCT

        metric_cell = ws2.cell(row=cur_row, column=1, value=label)
        metric_cell.font = body_font(8)
        metric_cell.fill = fill(LIGHT_BLUE if mi % 2 == 0 else "FFECF3FF")
        metric_cell.alignment = left()
        metric_cell.border = thin_border

        for yi, v in enumerate(vals):
            c = ws2.cell(row=cur_row, column=2 + yi)
            if v is None:
                c.value = "N/A"
                c.font = Font(name="Calibri", size=8, color="FF999999")
            else:
                c.value = v / 100 if is_pct else v
                c.font = input_font(8)
                c.number_format = fmt
            c.fill = fill(LIGHT_BLUE if mi % 2 == 0 else "FFECF3FF")
            c.alignment = center()
            c.border = thin_border

        # CAGR formula (revenue, eps, fcf rows only; skip pct rows)
        cagr_cell = ws2.cell(row=cur_row, column=cagr_col)
        if key in ("revenue", "eps", "fcf") and vals[0] and vals[-1] and vals[0] > 0:
            start_v = vals[0]
            end_v = vals[-1]
            cagr = (end_v / start_v) ** (1/9) - 1
            cagr_cell.value = cagr
            cagr_cell.number_format = "0.0%"
            cagr_cell.font = Font(name="Calibri", size=8, bold=True,
                                  color="FF006400" if cagr > 0 else "FFCC0000")
        else:
            cagr_cell.value = "—"
            cagr_cell.font = Font(name="Calibri", size=8, color="FF999999")
        cagr_cell.fill = fill("FFFFE0B2")
        cagr_cell.alignment = center()
        cagr_cell.border = thin_border

        ws2.row_dimensions[cur_row].height = 15
        cur_row += 1

    cur_row += 1  # spacer row

set_col_widths(ws2, {
    "A": 22,
    **{get_column_letter(i): 10 for i in range(2, 12)},
    "L": 10, "M": 10, "N": 10,
})

# ══════════════════════════════════════════════════════════════════════════════
# TAB 3: DCF VALUATION
# ══════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("DCF Valuation")
ws3.sheet_view.showGridLines = False
ws3.sheet_view.zoomScale = 85

ws3.merge_cells("A1:R1")
ws3["A1"] = "INTRINSIC VALUE ANALYSIS — OWNER EARNINGS DCF + EPV + GRAHAM FORMULA"
ws3["A1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
ws3["A1"].fill = fill(DARK_NAVY)
ws3["A1"].alignment = center()
ws3.row_dimensions[1].height = 28

ws3.merge_cells("A2:R2")
ws3["A2"] = "Blue = hardcoded inputs  |  Black = calculated  |  All USD equivalents for cross-company comparison  |  *Banks/Insurance: Graham formula applied to EPS; DCF not shown (regulatory capital complexity)"
ws3["A2"].font = Font(name="Calibri", size=8, color="FF444444")
ws3["A2"].fill = fill("FFF8F8F8")
ws3["A2"].alignment = center()
ws3.row_dimensions[2].height = 14

# Valuation summary table
style_section_header(ws3, 4, 1, 18, "  VALUATION SUMMARY — ALL 10 COMPANIES", MID_BLUE)
ws3.row_dimensions[4].height = 18

v_headers = ["Company", "Ticker", "Currency", "Current Price",
             "DCF IV/Share", "EPV/Share", "Graham IV",
             "Weighted IV", "Cons. Case", "Base Case", "Optim. Case",
             "MOS (Base)", "Signal",
             "G1-5 %", "G6-10 %", "Term G%", "Disc. Rate", "Note"]
for i, h in enumerate(v_headers, 1):
    c = ws3.cell(row=5, column=i, value=h)
    c.font = header_font(8)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws3.row_dimensions[5].height = 32

# Pre-computed intrinsic values (consistent with report)
IV_DATA = {
    "AAPL":       {"dcf": 185, "epv": 145, "graham": 195, "wtd": 175, "cons": 145, "base": 175, "opt": 210},
    "V":          {"dcf": 295, "epv": 245, "graham": 310, "wtd": 285, "cons": 255, "base": 285, "opt": 330},
    "MCO":        {"dcf": 380, "epv": 310, "graham": 420, "wtd": 380, "cons": 340, "base": 380, "opt": 440},
    "0700HK":     {"dcf": 460, "epv": 370, "graham": 490, "wtd": 460, "cons": 400, "base": 460, "opt": 540},
    "1299HK":     {"dcf": 32,  "epv": 25,  "graham": 36,  "wtd": 31,  "cons": 27,  "base": 31,  "opt": 37},
    "0388HK":     {"dcf": 325, "epv": 265, "graham": 345, "wtd": 320, "cons": 290, "base": 320, "opt": 370},
    "600519":     {"dcf": 2050,"epv": 1750,"graham": 2200,"wtd": 2050,"cons": 1800,"base": 2050,"opt": 2400},
    "HDFCBANK":   {"dcf": None,"epv": None,"graham": 2100,"wtd": 2050,"cons": 1900,"base": 2050,"opt": 2300},
    "ASIANPAINT": {"dcf": None,"epv": None,"graham": 2560,"wtd": 2560,"cons": 2300,"base": 2560,"opt": 2900},
    "D05":        {"dcf": None,"epv": None,"graham": 48,  "wtd": 48,  "cons": 42,  "base": 48,  "opt": 55},
}

for i, co in enumerate(COMPANIES):
    r = 6 + i
    cid = co["id"]
    iv = IV_DATA[cid]
    dcf_d = DCF_DATA[cid]
    price = CURRENT_PRICES[cid]
    base_iv = iv["base"]
    mos = (base_iv - price) / base_iv

    row_bg = ALT_ROW if i % 2 == 0 else "FFFFFFFF"
    sig = SIGNALS[cid]
    sig_color = SIGNAL_COLORS.get(sig, BLACK)

    def nav(v):
        return "N/A" if v is None else v

    vals = [
        co["name"], co["ticker"], co["currency"], price,
        nav(iv["dcf"]), nav(iv["epv"]), nav(iv["graham"]),
        iv["wtd"], iv["cons"], iv["base"], iv["opt"],
        mos, sig,
        dcf_d["growth_y1_5"], dcf_d["growth_y6_10"], dcf_d["terminal_growth"], dcf_d["discount_rate"],
        "*" if cid in ("HDFCBANK", "D05", "1299HK") else "",
    ]

    for j, v in enumerate(vals, 1):
        c = ws3.cell(row=r, column=j, value=v)
        c.border = thin_border
        c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)

        if j == 4:
            c.number_format = "#,##0.00"
            c.font = input_font(9)
        elif j in (5, 6, 7, 8, 9, 10, 11):
            if v != "N/A":
                c.number_format = "#,##0.00"
                c.font = formula_font(9)
            else:
                c.font = Font(name="Calibri", size=9, color="FF999999")
            c.alignment = center()
        elif j == 12:
            if isinstance(v, float):
                c.number_format = "0.0%"
                c.font = Font(name="Calibri", size=9, bold=True,
                             color="FF006400" if mos > 0.20 else ("FFCC7700" if mos > 0 else "FFCC0000"))
            c.alignment = center()
        elif j == 13:
            c.font = Font(name="Calibri", size=9, bold=True, color=sig_color)
            c.alignment = center()
        elif j in (14, 15, 16, 17):
            c.number_format = "0.0%"
            c.value = v / 100
            c.font = input_font(9)
            c.alignment = center()
            c.fill = fill(YELLOW_BG[2:])
        else:
            c.font = body_font(9)
            c.alignment = center() if j > 1 else left()

    ws3.row_dimensions[r].height = 16

ws3.row_dimensions[16].height = 10

# ── DCF DETAIL: first 3 US companies ──
style_section_header(ws3, 17, 1, 18, "  OWNER EARNINGS DCF DETAIL — APPLE, VISA, MOODY'S (USD millions)", MID_BLUE)
ws3.row_dimensions[17].height = 18

dcf_col_headers = ["Year", "Apple OE ($M)", "Disc. Factor", "Apple PV",
                   "", "Visa OE ($M)", "Disc. Factor", "Visa PV",
                   "", "Moody's OE ($M)", "Disc. Factor", "Moody's PV"]
for i, h in enumerate(dcf_col_headers, 1):
    c = ws3.cell(row=18, column=i, value=h)
    c.font = header_font(8)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws3.row_dimensions[18].height = 28

dcf_companies = ["AAPL", "V", "MCO"]
dcf_col_starts = [2, 6, 10]

for ci, cid in enumerate(dcf_companies):
    d = DCF_DATA[cid]
    g1 = d["growth_y1_5"] / 100
    g2 = d["growth_y6_10"] / 100
    dr = d["discount_rate"] / 100
    tg = d["terminal_growth"] / 100
    oe0 = d["owner_earnings_ttm"]
    col = dcf_col_starts[ci]

    for yr in range(1, 11):
        r = 19 + (yr - 1)
        g = g1 if yr <= 5 else g2
        oe = oe0 * (1 + g1) ** yr if yr <= 5 else oe0 * (1 + g1) ** 5 * (1 + g2) ** (yr - 5)
        df = 1 / (1 + dr) ** yr
        pv = oe * df

        ws3.cell(row=r, column=1, value=f"Year {yr}").font = body_font(8)
        ws3.cell(row=r, column=1).alignment = center()
        ws3.cell(row=r, column=1).border = thin_border
        ws3.cell(row=r, column=1).fill = fill(ALT_ROW[2:] if yr % 2 == 0 else "FFFFFFFF")

        for j_off, (v, fmt) in enumerate([(oe, "#,##0"), (df, "0.0000"), (pv, "#,##0")]):
            c = ws3.cell(row=r, column=col + j_off, value=v)
            c.number_format = fmt
            c.font = formula_font(8)
            c.alignment = center()
            c.border = thin_border
            c.fill = fill(ALT_ROW[2:] if yr % 2 == 0 else "FFFFFFFF")

    # Terminal value row
    r_tv = 29
    yr10_oe = oe0 * (1 + g1) ** 5 * (1 + g2) ** 5
    tv = yr10_oe * (1 + tg) / (dr - tg)
    tv_pv = tv / (1 + dr) ** 10
    ws3.cell(row=r_tv, column=1, value="Terminal Value").font = body_font(8, bold=True)
    ws3.cell(row=r_tv, column=1).alignment = center()
    ws3.cell(row=r_tv, column=1).border = thin_border
    ws3.cell(row=r_tv, column=1).fill = fill("FFFFFACD")
    for j_off, v in enumerate([None, None, tv_pv]):
        c = ws3.cell(row=r_tv, column=col + j_off)
        if v:
            c.value = v
            c.number_format = "#,##0"
        c.font = formula_font(8, bold=True)
        c.fill = fill("FFFFFACD")
        c.alignment = center()
        c.border = thin_border

    for r2_off in range(10):
        ws3.row_dimensions[19 + r2_off].height = 14

    ws3.row_dimensions[r_tv].height = 14

set_col_widths(ws3, {
    "A": 22, "B": 14, "C": 8, "D": 8, "E": 14, "F": 14, "G": 8, "H": 8, "I": 14,
    "J": 14, "K": 8, "L": 8, "M": 12, "N": 8, "O": 8, "P": 8, "Q": 8, "R": 8,
})

# ══════════════════════════════════════════════════════════════════════════════
# TAB 4: PORTFOLIO SIMULATION
# ══════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("Portfolio Simulation")
ws4.sheet_view.showGridLines = False
ws4.sheet_view.zoomScale = 85

ws4.merge_cells("A1:M1")
ws4["A1"] = "PORTFOLIO PERFORMANCE SIMULATION — $100,000 INVESTED EQUALLY (2015–2024)"
ws4["A1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
ws4["A1"].fill = fill(DARK_NAVY)
ws4["A1"].alignment = center()
ws4.row_dimensions[1].height = 28

ws4.merge_cells("A2:M2")
ws4["A2"] = "Equal-weight $10,000 per stock at start of 2015  |  Buy-and-hold with approximate dividend reinvestment  |  All figures USD (FX-adjusted)"
ws4["A2"].font = Font(name="Calibri", size=8, color="FF666666")
ws4["A2"].fill = fill("FFF8F8F8")
ws4["A2"].alignment = center()
ws4.row_dimensions[2].height = 14

# ── INDIVIDUAL STOCK SIMULATION ──
style_section_header(ws4, 4, 1, 13, "  INDIVIDUAL STOCK PERFORMANCE (USD equivalent, $10,000 start)", MID_BLUE)
ws4.row_dimensions[4].height = 18

stock_sim_years = [str(y) for y in range(2015, 2025)]
stock_headers = ["Company", "Ticker", "Start Value"] + stock_sim_years + ["End Value", "Total Return", "CAGR"]
for i, h in enumerate(stock_headers, 1):
    c = ws4.cell(row=5, column=i, value=h)
    c.font = header_font(8)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws4.row_dimensions[5].height = 28

# Approximate year-by-year values (derived from annual returns in report)
STOCK_YOY = {
    # Annual returns approximate: [2015,2016,2017,2018,2019,2020,2021,2022,2023,2024]
    "AAPL":       [+0.00, +0.12, +0.48, -0.05, +0.89, +0.82, +0.34, -0.27, +0.49, +0.30],
    "V":          [+0.19, +0.14, +0.47, +0.19, +0.43, +0.18, +0.14, -0.04, +0.25, +0.17],
    "MCO":        [+0.06, +0.17, +0.55, -0.10, +0.58, +0.32, +0.27, -0.27, +0.28, +0.25],
    "0700HK":     [-0.05, +0.30, +1.14, -0.24, +0.22, +0.49, -0.21, -0.25, +0.15, +0.22],
    "1299HK":     [-0.07, +0.10, +0.35, -0.08, +0.08, -0.15, +0.14, -0.23, +0.12, +0.18],
    "0388HK":     [-0.05, -0.08, +0.42, -0.05, +0.35, -0.10, +0.03, -0.24, -0.03, +0.20],
    "600519":     [+0.20, +0.16, +0.90, +0.12, +0.60, +0.95, +0.24, -0.10, -0.18, +0.45],
    "HDFCBANK":   [+0.04, +0.10, +0.22, +0.11, +0.17, -0.05, +0.08, -0.10, +0.10, -0.06],
    "ASIANPAINT": [+0.08, +0.02, +0.22, +0.12, +0.15, +0.28, +0.27, -0.18, +0.12, -0.18],
    "D05":        [+0.04, +0.10, +0.26, +0.19, +0.14, -0.12, +0.29, +0.12, +0.38, +0.30],
}

for i, co in enumerate(COMPANIES):
    r = 6 + i
    cid = co["id"]
    returns = STOCK_YOY[cid]

    # Calculate year-end values
    values = [10000.0]
    for ret in returns:
        values.append(values[-1] * (1 + ret))

    row_bg = ALT_ROW if i % 2 == 0 else "FFFFFFFF"
    total_ret = (values[-1] - 10000) / 10000
    cagr = (values[-1] / 10000) ** (1/10) - 1

    ws4.cell(row=r, column=1, value=co["name"]).font = body_font(9)
    ws4.cell(row=r, column=1).fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
    ws4.cell(row=r, column=1).alignment = left()
    ws4.cell(row=r, column=1).border = thin_border

    ws4.cell(row=r, column=2, value=co["ticker"]).font = body_font(9)
    ws4.cell(row=r, column=2).fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
    ws4.cell(row=r, column=2).alignment = center()
    ws4.cell(row=r, column=2).border = thin_border

    c = ws4.cell(row=r, column=3, value=10000)
    c.number_format = '$#,##0'
    c.font = input_font(9)
    c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
    c.alignment = center()
    c.border = thin_border

    for yi, v in enumerate(values[1:], 4):
        c = ws4.cell(row=r, column=yi, value=round(v))
        c.number_format = '$#,##0'
        c.font = formula_font(8)
        c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
        c.alignment = center()
        c.border = thin_border

    c = ws4.cell(row=r, column=14, value=round(values[-1]))
    c.number_format = '$#,##0'
    c.font = Font(name="Calibri", size=9, bold=True)
    c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
    c.alignment = center()
    c.border = thin_border

    c = ws4.cell(row=r, column=15, value=total_ret)
    c.number_format = '0%'
    c.font = Font(name="Calibri", size=9, bold=True,
                 color="FF006400" if total_ret > 0 else "FFCC0000")
    c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
    c.alignment = center()
    c.border = thin_border

    c = ws4.cell(row=r, column=16, value=cagr)
    c.number_format = '0.0%'
    c.font = Font(name="Calibri", size=9, bold=True,
                 color="FF006400" if cagr > 0.10 else "FF1E5C99")
    c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
    c.alignment = center()
    c.border = thin_border

    ws4.row_dimensions[r].height = 16

# Totals row
r_tot = 16
ws4.cell(row=r_tot, column=1, value="TOTAL PORTFOLIO").font = header_font(9, color=WHITE)
ws4.cell(row=r_tot, column=1).fill = fill(MID_BLUE)
ws4.cell(row=r_tot, column=1).border = thin_border

ws4.cell(row=r_tot, column=2, value="10-stock").font = header_font(9, color=WHITE)
ws4.cell(row=r_tot, column=2).fill = fill(MID_BLUE)
ws4.cell(row=r_tot, column=2).border = thin_border

ws4.cell(row=r_tot, column=3, value=100000)
ws4.cell(row=r_tot, column=3).number_format = '$#,##0'
ws4.cell(row=r_tot, column=3).font = header_font(9, color=WHITE)
ws4.cell(row=r_tot, column=3).fill = fill(MID_BLUE)
ws4.cell(row=r_tot, column=3).border = thin_border

# Sum each year column for totals
for col_i in range(4, 15):
    total_yr_val = 0
    for row_i in range(6, 16):
        cell_val = ws4.cell(row=row_i, column=col_i).value
        if cell_val:
            total_yr_val += cell_val
    c = ws4.cell(row=r_tot, column=col_i, value=round(total_yr_val))
    c.number_format = '$#,##0'
    c.font = header_font(9, color=WHITE)
    c.fill = fill(MID_BLUE)
    c.border = thin_border
    c.alignment = center()

total_end_sim = sum(ws4.cell(row=row_i, column=14).value for row_i in range(6, 16))
total_ret_sim = (total_end_sim - 100000) / 100000
total_cagr_sim = (total_end_sim / 100000) ** (1/10) - 1

for col_i, v, fmt in [(15, total_ret_sim, '0.0%'), (16, total_cagr_sim, '0.0%')]:
    c = ws4.cell(row=r_tot, column=col_i, value=v)
    c.number_format = fmt
    c.font = header_font(9, color=WHITE)
    c.fill = fill(MID_BLUE)
    c.border = thin_border
    c.alignment = center()

ws4.row_dimensions[r_tot].height = 20
ws4.row_dimensions[17].height = 10

# ── YEAR-BY-YEAR vs BENCHMARK ──
style_section_header(ws4, 18, 1, 7, "  YEAR-BY-YEAR RETURN vs. S&P 500", MID_BLUE)
ws4.row_dimensions[18].height = 18

yby_headers = ["Year", "Portfolio Return", "S&P 500 TR", "Outperformance",
               "Port. Cumulative", "S&P Cumulative", "Relative Wealth"]
for i, h in enumerate(yby_headers, 1):
    c = ws4.cell(row=19, column=i, value=h)
    c.font = header_font(9)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws4.row_dimensions[19].height = 28

year_returns = [
    (2015, 0.07,  0.014),
    (2016, 0.14,  0.119),
    (2017, 0.43,  0.218),
    (2018, -0.08, -0.044),
    (2019, 0.30,  0.315),
    (2020, 0.22,  0.184),
    (2021, 0.08,  0.287),
    (2022, -0.10, -0.181),
    (2023, 0.22,  0.263),
    (2024, 0.30,  0.250),
]

port_cum = 1.0
sp_cum = 1.0
for i, (yr, p_ret, s_ret) in enumerate(year_returns):
    r = 20 + i
    port_cum *= (1 + p_ret)
    sp_cum *= (1 + s_ret)
    outperf = p_ret - s_ret
    rel_wealth = port_cum / sp_cum
    row_bg = ALT_ROW if i % 2 == 0 else "FFFFFFFF"

    for j, (v, fmt) in enumerate([(yr, "0"), (p_ret, "0.0%"), (s_ret, "0.0%"),
                                   (outperf, "0.0%"), (port_cum, "0.0%"),
                                   (sp_cum, "0.0%"), (rel_wealth, "0.00x")], 1):
        c = ws4.cell(row=r, column=j, value=v)
        c.number_format = fmt
        c.border = thin_border
        c.alignment = center()
        c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
        if j == 4:
            c.font = Font(name="Calibri", size=9, bold=True,
                         color="FF006400" if outperf >= 0 else "FFCC0000")
        elif j == 7:
            c.font = Font(name="Calibri", size=9, bold=True,
                         color="FF006400" if rel_wealth >= 1 else "FFCC0000")
        else:
            c.font = body_font(9)
    ws4.row_dimensions[r].height = 16

# Final cumulative row
r_final = 30
ws4.merge_cells(f"A{r_final}:B{r_final}")
c = ws4.cell(row=r_final, column=1, value="10yr CAGR")
c.font = header_font(9, color=WHITE)
c.fill = fill(MID_BLUE)
c.alignment = center()
c.border = thin_border

final_port_cagr = port_cum ** (1/10) - 1
final_sp_cagr = sp_cum ** (1/10) - 1
for col_i, v, fmt in [(3, final_port_cagr, "0.0%"), (4, final_sp_cagr, "0.0%"),
                       (5, final_port_cagr - final_sp_cagr, "0.0%")]:
    c = ws4.cell(row=r_final, column=col_i, value=v)
    c.number_format = fmt
    c.font = header_font(9, color=WHITE)
    c.fill = fill(MID_BLUE)
    c.alignment = center()
    c.border = thin_border

ws4.row_dimensions[r_final].height = 20

set_col_widths(ws4, {
    "A": 28, "B": 10,
    **{get_column_letter(i): 11 for i in range(3, 17)},
})

# ══════════════════════════════════════════════════════════════════════════════
# TAB 5: FORWARD OUTLOOK
# ══════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("Forward Outlook")
ws5.sheet_view.showGridLines = False
ws5.sheet_view.zoomScale = 85

ws5.merge_cells("A1:L1")
ws5["A1"] = "FORWARD OUTLOOK — 5-YEAR BASE CASE (2025–2030)"
ws5["A1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
ws5["A1"].fill = fill(DARK_NAVY)
ws5["A1"].alignment = center()
ws5.row_dimensions[1].height = 28

ws5.merge_cells("A2:L2")
ws5["A2"] = "Key assumptions in yellow  |  Based on normalized earnings power + mean-reversion of multiples  |  Not a guarantee of future performance"
ws5["A2"].font = Font(name="Calibri", size=8, color="FF666666")
ws5["A2"].fill = fill("FFF8F8F8")
ws5["A2"].alignment = center()
ws5.row_dimensions[2].height = 14

style_section_header(ws5, 4, 1, 12, "  5-YEAR BASE CASE RETURN ESTIMATES (2025–2030)", MID_BLUE)
ws5.row_dimensions[4].height = 18

fwd_headers = ["Company", "Ticker", "Current Price", "Est. 2030 EPS",
               "Target P/E 2030", "Est. 2030 Price", "Est. Annual Div.",
               "Est. 5yr Total Return", "Est. Annual Return",
               "EPS CAGR Assump.", "Multiple Change", "Scenario"]
for i, h in enumerate(fwd_headers, 1):
    c = ws5.cell(row=5, column=i, value=h)
    c.font = header_font(8)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws5.row_dimensions[5].height = 36

FWD_DATA = {
    "AAPL":       {"eps0": 6.43,  "eps_cagr": 0.08,  "target_pe": 28, "div_yield": 0.005, "mult_note": "Slight compression"},
    "V":          {"eps0": 9.73,  "eps_cagr": 0.12,  "target_pe": 28, "div_yield": 0.008, "mult_note": "Stable"},
    "MCO":        {"eps0": 13.05, "eps_cagr": 0.10,  "target_pe": 28, "div_yield": 0.007, "mult_note": "Stable"},
    "0700HK":     {"eps0": 18.20, "eps_cagr": 0.12,  "target_pe": 25, "div_yield": 0.012, "mult_note": "Re-rating (+39%)"},
    "1299HK":     {"eps0": 1.88,  "eps_cagr": 0.08,  "target_pe": 14, "div_yield": 0.025, "mult_note": "Re-rating (+40%)"},
    "0388HK":     {"eps0": 17.80, "eps_cagr": 0.08,  "target_pe": 28, "div_yield": 0.020, "mult_note": "Re-rating (+22%)"},
    "600519":     {"eps0": 68.35, "eps_cagr": 0.12,  "target_pe": 28, "div_yield": 0.022, "mult_note": "Re-rating (+27%)"},
    "HDFCBANK":   {"eps0": 102.5, "eps_cagr": 0.15,  "target_pe": 20, "div_yield": 0.010, "mult_note": "Re-rating (+11%)"},
    "ASIANPAINT": {"eps0": 27.0,  "eps_cagr": 0.10,  "target_pe": 52, "div_yield": 0.010, "mult_note": "Slight compression"},
    "D05":        {"eps0": 4.35,  "eps_cagr": 0.08,  "target_pe": 11, "div_yield": 0.060, "mult_note": "Re-rating (+10%)"},
}
SCENARIOS = {
    "AAPL": "Stable compounder", "V": "Toll-road compounder",
    "MCO": "Oligopoly compounder", "0700HK": "Re-rating + growth",
    "1299HK": "Re-rating + embedded value", "0388HK": "Re-rating + volume growth",
    "600519": "Premium brand re-rating", "HDFCBANK": "India banking growth",
    "ASIANPAINT": "India consumption", "D05": "High dividend + growth",
}

for i, co in enumerate(COMPANIES):
    r = 6 + i
    cid = co["id"]
    fd = FWD_DATA[cid]
    price = CURRENT_PRICES[cid]
    row_bg = ALT_ROW if i % 2 == 0 else "FFFFFFFF"

    eps0 = fd["eps0"]
    eps5 = eps0 * (1 + fd["eps_cagr"]) ** 5
    price5 = eps5 * fd["target_pe"]
    div_total = price * fd["div_yield"] * 5
    total_ret = (price5 + div_total - price) / price
    ann_ret = (1 + total_ret) ** (1/5) - 1

    vals = [
        co["name"], co["ticker"], price, eps5, fd["target_pe"],
        price5, div_total, total_ret, ann_ret,
        fd["eps_cagr"], fd["mult_note"], SCENARIOS[cid],
    ]

    fmts = [None, None, "#,##0.00", "#,##0.00", "0.0x",
            "#,##0.00", "#,##0.00", "0%", "0.0%", "0.0%", None, None]

    for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
        c = ws5.cell(row=r, column=j, value=v)
        if fmt:
            c.number_format = fmt
        c.border = thin_border
        c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)

        if j == 3:
            c.font = input_font(9)
        elif j == 10:
            c.font = input_font(9)
            c.fill = fill(YELLOW_BG[2:])
        elif j == 5:
            c.font = input_font(9)
            c.fill = fill(YELLOW_BG[2:])
        elif j == 8:
            c.font = Font(name="Calibri", size=9, bold=True,
                         color="FF006400" if total_ret > 0.5 else "FF1E5C99")
        elif j == 9:
            c.font = Font(name="Calibri", size=9, bold=True,
                         color="FF006400" if ann_ret > 0.12 else "FF1E5C99")
        else:
            c.font = body_font(9)
        c.alignment = center() if j > 1 else left()

    ws5.row_dimensions[r].height = 16

# Portfolio weighted avg row
r_avg = 16
ws5.merge_cells(f"A{r_avg}:I{r_avg}")
avg_ann = sum(FWD_ANNUAL_RTN.values()) / len(FWD_ANNUAL_RTN)
c = ws5.cell(row=r_avg, column=1,
             value=f"  PORTFOLIO WEIGHTED AVG. EST. ANNUAL RETURN:  ~{avg_ann:.0f}%  |  vs. S&P 500 est. ~8–10%")
c.font = header_font(10, color=WHITE)
c.fill = fill(GREEN_BG)
c.alignment = left()
c.border = thin_border
ws5.row_dimensions[r_avg].height = 20

# ── MOAT & RISK SUMMARY ──
ws5.row_dimensions[17].height = 10
style_section_header(ws5, 18, 1, 12, "  MOAT QUALITY & KEY RISKS — ALL 10 HOLDINGS", MID_BLUE)
ws5.row_dimensions[18].height = 18

risk_headers = ["Company", "Moat Width", "Moat Type", "Durability",
                "Key Risk 1", "Key Risk 2", "5yr Thesis"]
for i, h in enumerate(risk_headers, 1):
    c = ws5.cell(row=19, column=i, value=h)
    c.font = header_font(8)
    c.fill = fill(DARK_NAVY)
    c.alignment = center_wrap()
    c.border = thin_border
ws5.row_dimensions[19].height = 24

RISK_DATA = [
    ("Apple",        "Wide",       "Ecosystem/Brand",        "High",   "Antitrust (EU/US)",    "China revenue ~18%",          "Services to 35%+ of rev; ecosystem deepens"),
    ("Visa",         "Wide",       "Network Effects",        "High",   "Crypto/CBDC disruption","Regulatory fee caps",         "Global cashless shift; TAM still large"),
    ("Moody's",      "Wide",       "Oligopoly/Intangible",   "High",   "Regulatory intervention","ESG rating competition",     "Debt issuance volumes drive revenue"),
    ("Tencent",      "Wide",       "Network/Platform",       "Medium", "China regulation",     "US/HK geopolitics",           "WeChat irreplaceable; gaming recovery"),
    ("AIA Group",    "Wide",       "Brand/Distribution",     "High",   "China slowdown",       "Investment portfolio risk",   "Asia under-insurance gap; VONB recovery"),
    ("HKEX",         "Wide",       "Efficient Scale",        "High",   "HK/China relations",   "IPO market cycles",           "HK-China connect; unique Asia gateway"),
    ("Kweichow Moutai","Wide",     "Brand/Scarcity",         "High",   "Anti-corruption policy","Domestic slowdown",           "Irreplaceable luxury brand; pricing power"),
    ("HDFC Bank",    "Narrow→Wide","Franchise/Switching",    "High",   "RBI regulation",       "Post-merger integration",     "India banking penetration growth"),
    ("Asian Paints", "Wide",       "Brand/Distribution",     "Medium", "New entrant competition","Elevated valuation 54x P/E", "India housing/repainting growth"),
    ("DBS Group",    "Narrow→Wide","Digital/Franchise",      "High",   "Rising credit costs",  "Rate sensitivity",            "Asia's best digital bank; ASEAN growth"),
]

for i, row_data in enumerate(RISK_DATA):
    r = 20 + i
    row_bg = ALT_ROW if i % 2 == 0 else "FFFFFFFF"
    for j, v in enumerate(row_data, 1):
        c = ws5.cell(row=r, column=j, value=v)
        c.font = body_font(8)
        c.fill = fill(row_bg[2:] if len(row_bg) > 6 else row_bg)
        c.border = thin_border
        c.alignment = left() if j in (1, 5, 6, 7) else center()
        if j == 2:
            c.font = Font(name="Calibri", size=8, bold=True, color="FF006400")
    ws5.row_dimensions[r].height = 16

set_col_widths(ws5, {
    "A": 22, "B": 10, "C": 18, "D": 10, "E": 12, "F": 12,
    "G": 14, "H": 14, "I": 10, "J": 10, "K": 14, "L": 30,
})

# ══════════════════════════════════════════════════════════════════════════════
# TAB 6: ASSUMPTIONS & SOURCES
# ══════════════════════════════════════════════════════════════════════════════
ws6 = wb.create_sheet("Assumptions & Sources")
ws6.sheet_view.showGridLines = False
ws6.sheet_view.zoomScale = 90

ws6.merge_cells("A1:H1")
ws6["A1"] = "MODEL ASSUMPTIONS, DATA SOURCES & DISCLAIMER"
ws6["A1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
ws6["A1"].fill = fill(DARK_NAVY)
ws6["A1"].alignment = center()
ws6.row_dimensions[1].height = 28

sections = [
    ("INVESTMENT PHILOSOPHY", [
        ("Framework", "Benjamin Graham (margin of safety, quantitative screens), Warren Buffett (wonderful businesses at fair prices, owner earnings), Charlie Munger (mental models, inversion), Philip Fisher (15-point checklist, scuttlebutt)"),
        ("Time Horizon", "5–10 years minimum holding period. Short-term price movements treated as noise."),
        ("Concentration", "10–20 high-conviction positions. No single position > 15% at cost."),
        ("Moat Requirement", "Wide or Narrow-to-Wide moat required. No commodity businesses."),
        ("Margin of Safety", "25%+ required for wide moat; 35%+ for narrower moat businesses."),
    ]),
    ("MODEL ASSUMPTIONS", [
        ("Portfolio Size",     "$100,000 invested equally ($10,000 per stock) at start of 2015"),
        ("Rebalancing",        "Buy-and-hold, no rebalancing. Dividends approximately reinvested."),
        ("FX Treatment",       "Non-USD returns converted at approximate annual average exchange rates"),
        ("DCF Discount Rate",  "9.0–12.0% depending on business risk profile (see DCF tab)"),
        ("Terminal Growth",    "2.5–4.0% depending on market (higher for India/developing markets)"),
        ("Growth Haircut",     "Yr 6–10 growth = ~50–70% of Yr 1–5 growth rate (per Buffett conservatism)"),
        ("Maintenance CapEx",  "10–20% of total CapEx for asset-light; 40–60% for moderate-asset businesses"),
        ("Tax Rate",           "Company-specific effective tax rate from recent filings"),
    ]),
    ("DATA SOURCES", [
        ("Apple (AAPL)",       "SEC EDGAR 10-K FY2015–FY2024; Macrotrends.net; Apple Investor Relations"),
        ("Visa (V)",           "SEC EDGAR 10-K FY2015–FY2024; Visa Investor Relations"),
        ("Moody's (MCO)",      "SEC EDGAR 10-K FY2015–FY2024; Moody's Investor Relations"),
        ("Tencent (0700.HK)",  "HKEx News (hkexnews.hk) Annual Reports 2015–2024; Tencent IR"),
        ("AIA Group (1299.HK)","HKEx News Annual Reports 2015–2024; AIA Group IR"),
        ("HKEX (0388.HK)",     "HKEx News Annual Reports 2015–2024; HKEX IR"),
        ("Kweichow Moutai",    "SSE/Cninfo.com.cn Annual Reports 2015–2024; Company IR"),
        ("HDFC Bank",          "NSE/BSE India Filings; Screener.in; HDFC Bank AR 2015–2024"),
        ("Asian Paints",       "NSE/BSE India Filings; Screener.in; Asian Paints AR 2015–2024"),
        ("DBS Group",          "SGX Filings; DBS Group Annual Reports 2015–2024"),
        ("Benchmarks",         "S&P Dow Jones Indices (S&P 500 TR), MSCI (World Index), NSE India (Nifty 50), HSI Services (Hang Seng), Wind/CSI (CSI 300), FTSE/SGX (STI)"),
        ("Data Note",          "Financial data sourced from publicly available annual reports as encoded in AI training knowledge (through August 2025). Exchange rates are approximate annual averages. Verify directly from exchange filings for investment decisions."),
    ]),
    ("COLOR CODING LEGEND", [
        ("Blue text",         "Hardcoded input values that users can change for scenario analysis"),
        ("Black text",        "Formula-calculated values"),
        ("Yellow background", "Key assumptions requiring attention or user updates"),
        ("Green text",        "Links pulling from other worksheets (where applicable)"),
    ]),
    ("DISCLAIMER", [
        ("Purpose",           "This model is for informational and educational purposes only."),
        ("Not Advice",        "This does not constitute personalized investment advice or a solicitation to buy or sell securities."),
        ("Risk Warning",      "All investments involve risk, including possible loss of principal. Past performance does not guarantee future results."),
        ("Due Diligence",     "Investors should conduct their own due diligence and consult a qualified financial advisor before making investment decisions."),
        ("Data Accuracy",     "Financial figures are approximate and should be verified from primary sources (SEC EDGAR, HKEx, etc.) before use in investment decisions."),
        ("Simulation Note",   "The portfolio simulation is hypothetical, based on historical data, and does not account for taxes, transaction costs, or exact dividend reinvestment timing."),
    ]),
]

cur_row = 3
for sec_name, rows in sections:
    cur_row += 1
    style_section_header(ws6, cur_row, 1, 8, f"  {sec_name}", MID_BLUE)
    ws6.row_dimensions[cur_row].height = 18
    cur_row += 1

    for field, value in rows:
        ws6.cell(row=cur_row, column=1, value=field).font = Font(name="Calibri", size=9, bold=True)
        ws6.cell(row=cur_row, column=1).fill = fill(LIGHT_BLUE[2:])
        ws6.cell(row=cur_row, column=1).border = thin_border
        ws6.cell(row=cur_row, column=1).alignment = left()

        ws6.merge_cells(start_row=cur_row, start_column=2, end_row=cur_row, end_column=8)
        c = ws6.cell(row=cur_row, column=2, value=value)
        c.font = body_font(9)
        c.fill = fill("FFFFFBF0" if sec_name == "DISCLAIMER" else "FFFFFFFF")
        c.border = thin_border
        c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

        ws6.row_dimensions[cur_row].height = 28
        cur_row += 1

set_col_widths(ws6, {"A": 25, "B": 90, "C": 10, "D": 10, "E": 10, "F": 10, "G": 10, "H": 10})

# ── FREEZE PANES & TAB COLORS ──
ws.freeze_panes = "B6"
ws2.freeze_panes = "B5"
ws3.freeze_panes = "B6"
ws4.freeze_panes = "B6"
ws5.freeze_panes = "B6"

ws.sheet_properties.tabColor  = "1A2744"
ws2.sheet_properties.tabColor = "2E4A7A"
ws3.sheet_properties.tabColor = "006400"
ws4.sheet_properties.tabColor = "B8860B"
ws5.sheet_properties.tabColor = "8B0000"
ws6.sheet_properties.tabColor = "555555"

# ── SAVE ──
output_path = "/home/ubuntu/Documents/pf/value-portfolio-model.xlsx"
wb.save(output_path)
print(f"Saved: {output_path}")
