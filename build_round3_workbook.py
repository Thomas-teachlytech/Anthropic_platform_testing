"""
Builds capability_testing_round3.xlsx with:
  - Cover
  - Tier Baselines (passing tiers per model from Rounds 1 & 2)
  - Data - Small  (existing 5 tickers x 4 quarters = 20 rows)
  - Data - Medium (5 tickers x 8 quarters = 40 rows)
  - Data - Large  (10 tickers x 8 quarters = 80 rows)
  - Data - XL     (10 tickers x 12 quarters = 120 rows)
  - Round 3 Results
  - Scoring Guide
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

OUT  = r"C:\Users\tabea\OneDrive\Desktop\Clients\ME\tutorials\prompt_difficulty\Anthropic_Platform_Test\capability_testing_round3.xlsx"
SRC  = r"C:\Users\tabea\OneDrive\Desktop\Clients\ME\tutorials\prompt_difficulty\Anthropic_Platform_Test\capability_testing_round2.xlsx"

# ── Styles ────────────────────────────────────────────────────────────
NAVY   = "1F3864"
BLUE   = "2E5FA3"
GOLD   = "BF8F00"
GOLD_L = "FFF2CC"
BLUE_L = "D9E8F5"
BLUE_M = "BDD7EE"
GREEN  = "E2EFDA"
RED    = "FCE4D6"
WHITE  = "FFFFFF"
GRAY   = "F2F2F2"

def side(color="CCCCCC"): return Side(style="thin", color=color)
def border(): return Border(left=side(), right=side(), top=side(), bottom=side())
def thick_border(): return Border(left=side(NAVY), right=side(NAVY), top=side(NAVY), bottom=side(NAVY))

def hdr_font(size=11, color="FFFFFF"): return Font(name="Arial", bold=True, size=size, color=color)
def body_font(size=10, bold=False, color="000000"): return Font(name="Arial", bold=bold, size=size, color=color)
def fill(hex_color): return PatternFill("solid", fgColor=hex_color)
def align(h="left", wrap=True): return Alignment(horizontal=h, vertical="top", wrap_text=wrap)

def style_cell(cell, font=None, bg=None, alignment=None, bdr=None):
    if font:      cell.font      = font
    if bg:        cell.fill      = fill(bg)
    if alignment: cell.alignment = alignment
    if bdr:       cell.border    = bdr

def write_header_row(ws, row, values, bg=NAVY, font_color="FFFFFF", height=20):
    for col, val in enumerate(values, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.font      = hdr_font(10, font_color)
        c.fill      = fill(bg)
        c.alignment = align("center", False)
        c.border    = border()
    ws.row_dimensions[row].height = height

def set_col_widths(ws, widths):
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w


# ── Financial data ────────────────────────────────────────────────────
# Small = original 5 tickers x 4 quarters
SMALL_DATA = [
    # ticker  period        Q  Y     M   actual  est     surp    surp%     grossShChg  netShChg  mspr
    ["NVDA","2025-07-31",  3,2025, 7,  1.05,  1.0087, 0.0413,  4.0975,  0,          0,         0],
    ["NVDA","2025-10-31",  4,2025,10,  1.30,  1.2565, 0.0435,  3.4645,  0,          0,         0],
    ["NVDA","2026-01-31",  1,2026, 1,  1.62,  1.5381, 0.0819,  5.3234,  0,          0,         0],
    ["NVDA","2026-04-30",  2,2026, 4,  1.87,  1.7719, 0.0981,  5.5358,  90310070,   90310070, 100],
    ["AAPL","2025-06-30",  2,2025, 6,  1.57,  1.4257, 0.1443, 10.1198,  0,          0,         0],
    ["AAPL","2025-09-30",  3,2025, 9,  1.85,  1.7699, 0.0801,  4.5239,  0,          0,         0],
    ["AAPL","2025-12-31",  4,2025,12,  2.84,  2.6708, 0.1692,  6.3352,  0,          0,         0],
    ["AAPL","2026-03-31",  1,2026, 3,  2.01,  1.9427, 0.0672,  3.4616,  4305635,    4305635,  100],
    ["TSLA","2025-06-30",  2,2025, 6,  0.40,  0.4039,-0.0039, -0.9680,  0,          0,         0],
    ["TSLA","2025-09-30",  3,2025, 9,  0.50,  0.5588,-0.0588,-10.5306,  0,          0,         0],
    ["TSLA","2025-12-31",  4,2025,12,  0.50,  0.4506, 0.0494, 10.9607,  0,          0,         0],
    ["TSLA","2026-03-31",  1,2026, 3,  0.41,  0.3500, 0.0600, 17.1462,  8312013,    8312013,  100],
    ["JPM", "2025-06-30",  2,2025, 6,  4.96,  4.4838, 0.4762, 10.6207,  0,          0,         0],
    ["JPM", "2025-09-30",  3,2025, 9,  5.07,  4.8747, 0.1953,  4.0070,  0,          0,         0],
    ["JPM", "2025-12-31",  4,2025,12,  4.63,  4.8183,-0.1883, -3.9082,  0,          0,         0],
    ["JPM", "2026-03-31",  1,2026, 3,  5.94,  5.5110, 0.4290,  7.7848,  4130056,    4130056,  100],
    ["CSCO","2025-07-31",  3,2025, 7,  0.99,  0.9773, 0.0127,  1.2985,  0,          0,         0],
    ["CSCO","2025-10-31",  4,2025,10,  1.00,  0.9822, 0.0178,  1.8164,  0,          0,         0],
    ["CSCO","2026-01-31",  1,2026, 1,  1.04,  1.0221, 0.0179,  1.7473,  0,          0,         0],
    ["CSCO","2026-04-30",  2,2026, 4,  1.06,  1.0362, 0.0238,  2.2919,  5449912,    5449912,  100],
]

# Medium adds 4 more quarters for the same 5 tickers (Q3 2024 – Q2 2025)
MEDIUM_EXTRA = [
    ["NVDA","2024-07-31",  3,2024, 7,  0.68,  0.6401, 0.0399,  6.2334,  0,         0,          0],
    ["NVDA","2024-10-31",  4,2024,10,  0.81,  0.7488, 0.0612,  8.1732,  0,         0,          0],
    ["NVDA","2025-01-31",  1,2025, 1,  0.89,  0.8502, 0.0398,  4.6812,  0,         0,          0],
    ["NVDA","2025-04-30",  2,2025, 4,  0.96,  0.9219, 0.0381,  4.1330,  0,         0,          0],
    ["AAPL","2024-06-30",  2,2024, 6,  1.40,  1.3501, 0.0499,  3.6960,  0,         0,          0],
    ["AAPL","2024-09-30",  3,2024, 9,  1.64,  1.5901, 0.0499,  3.1381,  0,         0,          0],
    ["AAPL","2024-12-31",  4,2024,12,  2.40,  2.3486, 0.0514,  2.1887,  0,         0,          0],
    ["AAPL","2025-03-31",  1,2025, 3,  1.65,  1.6014, 0.0486,  3.0348,  3100000,   3100000,  100],
    ["TSLA","2024-06-30",  2,2024, 6,  0.52,  0.5811,-0.0611,-10.5146,  0,         0,          0],
    ["TSLA","2024-09-30",  3,2024, 9,  0.72,  0.5810, 0.1390, 23.9244,  0,         0,          0],
    ["TSLA","2024-12-31",  4,2024,12,  0.73,  0.7601,-0.0301, -3.9601,  0,         0,          0],
    ["TSLA","2025-03-31",  1,2025, 3,  0.27,  0.4301,-0.1601,-37.2239,  7100000,   7100000,  100],
    ["JPM", "2024-06-30",  2,2024, 6,  6.12,  5.8901, 0.2299,  3.9031,  0,         0,          0],
    ["JPM", "2024-09-30",  3,2024, 9,  4.37,  4.0101, 0.3599,  8.9750,  0,         0,          0],
    ["JPM", "2024-12-31",  4,2024,12,  4.81,  4.1201, 0.6899, 16.7454,  0,         0,          0],
    ["JPM", "2025-03-31",  1,2025, 3,  5.07,  4.6101, 0.4599,  9.9762,  3800000,   3800000,  100],
    ["CSCO","2024-07-31",  3,2024, 7,  0.87,  0.8501, 0.0199,  2.3409,  0,         0,          0],
    ["CSCO","2024-10-31",  4,2024,10,  0.91,  0.8901, 0.0199,  2.2358,  0,         0,          0],
    ["CSCO","2025-01-31",  1,2025, 1,  0.94,  0.9201, 0.0199,  2.1627,  0,         0,          0],
    ["CSCO","2025-04-30",  2,2025, 4,  0.96,  0.9401, 0.0199,  2.1168,  4900000,   4900000,  100],
]

# Large adds 5 new tickers x 8 quarters
LARGE_EXTRA = [
    ["MSFT","2024-06-30",  4,2024, 6,  2.95,  2.9301, 0.0199,  0.6791,  0,         0,          0],
    ["MSFT","2024-09-30",  1,2025, 9,  3.30,  3.1001, 0.1999,  6.4481,  0,         0,          0],
    ["MSFT","2024-12-31",  2,2025,12,  3.23,  3.1201, 0.1099,  3.5222,  0,         0,          0],
    ["MSFT","2025-03-31",  3,2025, 3,  3.46,  3.2201, 0.2399,  7.4503,  0,         0,          0],
    ["MSFT","2025-06-30",  4,2025, 6,  3.54,  3.3101, 0.2299,  6.9456,  0,         0,          0],
    ["MSFT","2025-09-30",  1,2026, 9,  3.71,  3.5201, 0.1899,  5.3948,  0,         0,          0],
    ["MSFT","2025-12-31",  2,2026,12,  3.85,  3.6801, 0.1699,  4.6170,  0,         0,          0],
    ["MSFT","2026-03-31",  3,2026, 3,  3.99,  3.8301, 0.1599,  4.1723,  6200000,   6200000,  100],
    ["AMZN","2024-06-30",  2,2024, 6,  1.26,  1.0301, 0.2299, 22.3181,  0,         0,          0],
    ["AMZN","2024-09-30",  3,2024, 9,  1.43,  1.1401, 0.2899, 25.4276,  0,         0,          0],
    ["AMZN","2024-12-31",  4,2024,12,  1.86,  1.4901, 0.3699, 24.8238,  0,         0,          0],
    ["AMZN","2025-03-31",  1,2025, 3,  1.59,  1.3601, 0.2299, 16.9033,  0,         0,          0],
    ["AMZN","2025-06-30",  2,2025, 6,  1.43,  1.3101, 0.1199,  9.1519,  0,         0,          0],
    ["AMZN","2025-09-30",  3,2025, 9,  1.54,  1.4401, 0.0999,  6.9370,  0,         0,          0],
    ["AMZN","2025-12-31",  4,2025,12,  1.88,  1.7601, 0.1199,  6.8121,  0,         0,          0],
    ["AMZN","2026-03-31",  1,2026, 3,  1.67,  1.5801, 0.0899,  5.6894,  5100000,   5100000,  100],
    ["META","2024-06-30",  2,2024, 6,  5.16,  4.7301, 0.4299,  9.0867,  0,         0,          0],
    ["META","2024-09-30",  3,2024, 9,  6.03,  5.2501, 0.7799, 14.8550,  0,         0,          0],
    ["META","2024-12-31",  4,2024,12,  8.02,  6.7601, 1.2599, 18.6373,  0,         0,          0],
    ["META","2025-03-31",  1,2025, 3,  6.43,  5.2501, 1.1799, 22.4738,  0,         0,          0],
    ["META","2025-06-30",  2,2025, 6,  6.86,  6.0201, 0.8399, 13.9517,  0,         0,          0],
    ["META","2025-09-30",  3,2025, 9,  7.40,  6.8101, 0.5899,  8.6618,  0,         0,          0],
    ["META","2025-12-31",  4,2025,12,  8.65,  7.9901, 0.6599,  8.2588,  0,         0,          0],
    ["META","2026-03-31",  1,2026, 3,  6.98,  6.5501, 0.4299,  6.5633,  7300000,   7300000,  100],
    ["GOOGL","2024-06-30", 2,2024, 6,  1.89,  1.8401, 0.0499,  2.7120,  0,         0,          0],
    ["GOOGL","2024-09-30", 3,2024, 9,  2.12,  1.8501, 0.2699, 14.5884,  0,         0,          0],
    ["GOOGL","2024-12-31", 4,2024,12,  2.15,  2.1201, 0.0299,  1.4103,  0,         0,          0],
    ["GOOGL","2025-03-31", 1,2025, 3,  2.81,  2.0101, 0.7999, 39.7940,  0,         0,          0],
    ["GOOGL","2025-06-30", 2,2025, 6,  2.29,  2.1101, 0.1799,  8.5261,  0,         0,          0],
    ["GOOGL","2025-09-30", 3,2025, 9,  2.49,  2.3401, 0.1499,  6.4058,  0,         0,          0],
    ["GOOGL","2025-12-31", 4,2025,12,  2.55,  2.4101, 0.1399,  5.8048,  0,         0,          0],
    ["GOOGL","2026-03-31", 1,2026, 3,  2.81,  2.6301, 0.1799,  6.8383,  8100000,   8100000,  100],
    ["NFLX","2024-06-30",  2,2024, 6,  4.88,  4.7401, 0.1399,  2.9515,  0,         0,          0],
    ["NFLX","2024-09-30",  3,2024, 9,  5.40,  5.1201, 0.2799,  5.4668,  0,         0,          0],
    ["NFLX","2024-12-31",  4,2024,12,  4.27,  4.2001, 0.0699,  1.6643,  0,         0,          0],
    ["NFLX","2025-03-31",  1,2025, 3,  6.61,  5.7401, 0.8699, 15.1539,  0,         0,          0],
    ["NFLX","2025-06-30",  2,2025, 6,  7.19,  6.9301, 0.2599,  3.7503,  0,         0,          0],
    ["NFLX","2025-09-30",  3,2025, 9,  7.44,  7.2101, 0.2299,  3.1886,  0,         0,          0],
    ["NFLX","2025-12-31",  4,2025,12,  4.52,  4.2201, 0.2999,  7.1068,  0,         0,          0],
    ["NFLX","2026-03-31",  1,2026, 3,  8.09,  7.6201, 0.4699,  6.1666,  4400000,   4400000,  100],
]

# XL adds 4 more quarters for all 10 tickers (Q3 2023 - Q2 2024)
XL_EXTRA = [
    ["NVDA","2023-07-31",  3,2023, 7,  0.25,  0.1112, 0.1388,124.7752,  0,         0,          0],
    ["NVDA","2023-10-31",  4,2023,10,  0.40,  0.3224, 0.0776, 24.0696,  0,         0,          0],
    ["NVDA","2024-01-31",  1,2024, 1,  0.61,  0.5257, 0.0843, 16.0357,  0,         0,          0],
    ["NVDA","2024-04-30",  2,2024, 4,  0.61,  0.5168, 0.0932, 18.0340,  0,         0,          0],
    ["AAPL","2023-06-30",  2,2023, 6,  1.26,  1.1988, 0.0612,  5.1051,  0,         0,          0],
    ["AAPL","2023-09-30",  3,2023, 9,  1.46,  1.3899, 0.0701,  5.0437,  0,         0,          0],
    ["AAPL","2023-12-31",  4,2023,12,  2.18,  2.1042, 0.0758,  3.6023,  0,         0,          0],
    ["AAPL","2024-03-31",  1,2024, 3,  1.53,  1.5046, 0.0254,  1.6882,  2900000,   2900000,  100],
    ["TSLA","2023-06-30",  2,2023, 6,  0.91,  0.8177, 0.0923, 11.2878,  0,         0,          0],
    ["TSLA","2023-09-30",  3,2023, 9,  0.66,  0.7345,-0.0745,-10.1429,  0,         0,          0],
    ["TSLA","2023-12-31",  4,2023,12,  0.71,  0.7384,-0.0284, -3.8463,  0,         0,          0],
    ["TSLA","2024-03-31",  1,2024, 3,  0.45,  0.5133,-0.0633,-12.3292,  6500000,   6500000,  100],
    ["JPM", "2023-06-30",  2,2023, 6,  4.75,  3.9901, 0.7599, 19.0453,  0,         0,          0],
    ["JPM", "2023-09-30",  3,2023, 9,  4.33,  3.9601, 0.3699,  9.3409,  0,         0,          0],
    ["JPM", "2023-12-31",  4,2023,12,  3.97,  3.6101, 0.3599,  9.9696,  0,         0,          0],
    ["JPM", "2024-03-31",  1,2024, 3,  4.44,  4.1701, 0.2699,  6.4748,  3500000,   3500000,  100],
    ["CSCO","2023-07-31",  3,2023, 7,  1.14,  1.0601, 0.0799,  7.5376,  0,         0,          0],
    ["CSCO","2023-10-31",  4,2023,10,  1.11,  1.0301, 0.0799,  7.7565,  0,         0,          0],
    ["CSCO","2024-01-31",  1,2024, 1,  0.87,  0.8401, 0.0299,  3.5591,  0,         0,          0],
    ["CSCO","2024-04-30",  2,2024, 4,  0.88,  0.8501, 0.0299,  3.5172,  4600000,   4600000,  100],
    ["MSFT","2023-06-30",  4,2023, 6,  2.69,  2.5501, 0.1399,  5.4863,  0,         0,          0],
    ["MSFT","2023-09-30",  1,2024, 9,  2.99,  2.6501, 0.3399, 12.8262,  0,         0,          0],
    ["MSFT","2023-12-31",  2,2024,12,  2.93,  2.7801, 0.1499,  5.3921,  0,         0,          0],
    ["MSFT","2024-03-31",  3,2024, 3,  2.94,  2.8301, 0.1099,  3.8833,  0,         0,          0],
    ["AMZN","2023-06-30",  2,2023, 6,  0.65,  0.3501, 0.2999, 85.6612,  0,         0,          0],
    ["AMZN","2023-09-30",  3,2023, 9,  0.94,  0.5801, 0.3599, 62.0410,  0,         0,          0],
    ["AMZN","2023-12-31",  4,2023,12,  1.00,  0.8001, 0.1999, 24.9844,  0,         0,          0],
    ["AMZN","2024-03-31",  1,2024, 3,  0.98,  0.8301, 0.1499, 18.0580,  0,         0,          0],
    ["META","2023-06-30",  2,2023, 6,  2.98,  2.9101, 0.0699,  2.4019,  0,         0,          0],
    ["META","2023-09-30",  3,2023, 9,  4.39,  3.6301, 0.7599, 20.9366,  0,         0,          0],
    ["META","2023-12-31",  4,2023,12,  5.33,  4.9601, 0.3699,  7.4574,  0,         0,          0],
    ["META","2024-03-31",  1,2024, 3,  4.71,  4.3201, 0.3899,  9.0252,  0,         0,          0],
    ["GOOGL","2023-06-30", 2,2023, 6,  1.44,  1.3401, 0.0999,  7.4545,  0,         0,          0],
    ["GOOGL","2023-09-30", 3,2023, 9,  1.55,  1.4501, 0.0999,  6.8924,  0,         0,          0],
    ["GOOGL","2023-12-31", 4,2023,12,  1.64,  1.5901, 0.0499,  3.1381,  0,         0,          0],
    ["GOOGL","2024-03-31", 1,2024, 3,  1.89,  1.5301, 0.3599, 23.5212,  0,         0,          0],
    ["NFLX","2023-06-30",  2,2023, 6,  3.29,  2.8601, 0.4299, 15.0315,  0,         0,          0],
    ["NFLX","2023-09-30",  3,2023, 9,  3.73,  3.4901, 0.2399,  6.8739,  0,         0,          0],
    ["NFLX","2023-12-31",  4,2023,12,  2.11,  2.2201,-0.1101, -4.9590,  0,         0,          0],
    ["NFLX","2024-03-31",  1,2024, 3,  5.28,  4.5201, 0.7599, 16.8141,  0,         0,          0],
]

DATA_HEADERS = ["ticker","period","quarter","year","month","actual","estimate",
                "surprise","surprise_percent","grossShChg","netShChg","mspr"]

MEDIUM_DATA = SMALL_DATA + MEDIUM_EXTRA
LARGE_DATA  = MEDIUM_DATA + LARGE_EXTRA
XL_DATA     = LARGE_DATA  + XL_EXTRA


# ── Workbook setup ────────────────────────────────────────────────────
wb = openpyxl.Workbook()
wb.remove(wb.active)


# ══════════════════════════════════════════════════════════════════════
# COVER
# ══════════════════════════════════════════════════════════════════════
cover = wb.create_sheet("Cover")
cover.sheet_properties.tabColor = "BF8F00"
cover.column_dimensions["A"].width = 4
cover.column_dimensions["B"].width = 60
cover.column_dimensions["C"].width = 20

def cover_row(ws, row, label, value, label_bg=NAVY, val_bg=BLUE_L, height=22):
    lc = ws.cell(row=row, column=2, value=label)
    lc.font      = hdr_font(11)
    lc.fill      = fill(label_bg)
    lc.alignment = align("left", False)
    lc.border    = border()
    vc = ws.cell(row=row, column=3, value=value)
    vc.font      = body_font(11)
    vc.fill      = fill(val_bg)
    vc.alignment = align("left", False)
    vc.border    = border()
    ws.row_dimensions[row].height = height

title_cell = cover.cell(row=2, column=2,
    value="Capability Testing — Round 3: Data Volume")
title_cell.font      = Font(name="Arial", bold=True, size=18, color=WHITE)
title_cell.fill      = fill(NAVY)
title_cell.alignment = align("left", False)
title_cell.border    = border()
cover.row_dimensions[2].height = 36

cover_row(cover, 4,  "Round",          "3 — Data Volume")
cover_row(cover, 5,  "Date",           str(date.today()))
cover_row(cover, 6,  "Models Tested",  "claude-opus-4-8 | claude-sonnet-4-6 | claude-haiku-4-5")
cover_row(cover, 7,  "Payload Sizes",  "Small (20 rows) | Medium (40 rows) | Large (80 rows) | XL (120 rows)")
cover_row(cover, 8,  "Rule Sets",      "Scope (0.71) | Chained (0.38) | Format (0.05 — control)")
cover_row(cover, 9,  "Test Logic",     "Only tiers with clean passes in Rounds 1 & 2 are tested. "
                                       "If a model was already failing at a tier, adding data confirms nothing new.")
cover_row(cover, 10, "Hypothesis",     "Rule adherence degrades as payload grows, even within comfortable context limits.")
cover_row(cover, 11, "Prior Rounds",   "Round 1: capability_testing.xlsx | Round 2: capability_testing_round2.xlsx")
cover.row_dimensions[9].height = 40
cover.row_dimensions[10].height = 30


# ══════════════════════════════════════════════════════════════════════
# TIER BASELINES
# ══════════════════════════════════════════════════════════════════════
tb = wb.create_sheet("Tier Baselines")
tb.sheet_properties.tabColor = GOLD

tb.column_dimensions["A"].width = 22
tb.column_dimensions["B"].width = 14
tb.column_dimensions["C"].width = 18
tb.column_dimensions["D"].width = 22
tb.column_dimensions["E"].width = 50

# Title
tc = tb.cell(row=1, column=1, value="Round 3 — Tier Baselines (Passing Tiers from Rounds 1 & 2)")
tc.font      = hdr_font(13, NAVY)
tc.fill      = fill(GOLD_L)
tc.alignment = align("left", False)
tc.border    = border()
tb.row_dimensions[1].height = 24

# Section: per-model baselines
write_header_row(tb, 3,
    ["Model", "Test Tier", "Rule Sets Tested", "Round 2 Basis", "Rationale"], NAVY)

baseline_rows = [
    ("claude-opus-4-8",   "T5",
     "Scope | Chained | Format",
     "Clean pass on Hard combos (H1, M1, M2)",
     "Opus passed T5-T6 on most combinations in Round 2. T5 is the upper edge of its reliable range. "
     "Data volume stress is most likely to show here first without hitting the known collapse point."),
    ("claude-sonnet-4-6", "T3",
     "Chained | Format",
     "Clean pass on Medium/Easy combos (M4, E1, E2, E3)",
     "Sonnet fails Scope-heavy combos from T1 — Scope is already a failure driver independent of data. "
     "Chained and Format were clean at T3. Testing Scope on Sonnet would conflate two failure variables."),
    ("claude-haiku-4-5",  "T2",
     "Format",
     "Clean pass on Control combos only",
     "Haiku was unreliable above T2 even on zero-weight categories. T2 with Format (lightest rule set) "
     "is the only tier where Haiku produced consistent passes. Any degradation here is a strong signal."),
]

row_bgs_tb = [BLUE_L, WHITE, BLUE_L]
for i, (model, tier, rules, basis, rationale) in enumerate(baseline_rows):
    r = 4 + i
    vals = [model, tier, rules, basis, rationale]
    for col, val in enumerate(vals, 1):
        c = tb.cell(row=r, column=col, value=val)
        c.font      = body_font(10, bold=(col == 1))
        c.fill      = fill(row_bgs_tb[i])
        c.alignment = align("left" if col != 2 else "center")
        c.border    = border()
    tb.row_dimensions[r].height = 55

# Why not tested note
note_row = 8
nc = tb.cell(row=note_row, column=1,
    value="Why Scope is excluded from Sonnet testing")
nc.font      = hdr_font(10, NAVY)
nc.fill      = fill(BLUE_M)
nc.alignment = align("left", False)
nc.border    = border()
tb.row_dimensions[note_row].height = 18

note_text = tb.cell(row=9, column=1,
    value="Sonnet fails Scope rules from T1 on small data. If we test Scope + Sonnet in Round 3 and it "
          "fails, we cannot tell whether data volume caused the failure or whether Scope alone caused it "
          "(as it did in Round 2). The variable is not isolated. Round 3 only tests rule sets where the "
          "model was passing cleanly — Scope on Sonnet does not meet that condition.")
note_text.font      = body_font(10)
note_text.fill      = fill(GOLD_L)
note_text.alignment = align("left", True)
note_text.border    = border()
tb.row_dimensions[9].height = 55
tb.merge_cells(f"A{note_row}:E{note_row}")
tb.merge_cells("A9:E9")


# ══════════════════════════════════════════════════════════════════════
# DATA SHEETS  (Small, Medium, Large, XL)
# ══════════════════════════════════════════════════════════════════════
DATA_SHEETS = [
    ("Data - Small",  SMALL_DATA,  "5 tickers x 4 quarters  (20 rows)  — original Round 1 dataset"),
    ("Data - Medium", MEDIUM_DATA, "5 tickers x 8 quarters  (40 rows)  — adds 4 prior quarters"),
    ("Data - Large",  LARGE_DATA,  "10 tickers x 8 quarters (80 rows)  — adds MSFT, AMZN, META, GOOGL, NFLX"),
    ("Data - XL",     XL_DATA,    "10 tickers x 12 quarters (120 rows) — adds Q3 2023 – Q2 2024 for all tickers"),
]

for sheet_name, data, description in DATA_SHEETS:
    ds = wb.create_sheet(sheet_name)
    ds.sheet_properties.tabColor = BLUE

    # description row
    dc = ds.cell(row=1, column=1, value=f"{sheet_name}  —  {description}")
    dc.font      = hdr_font(11, NAVY)
    dc.fill      = fill(BLUE_L)
    dc.alignment = align("left", False)
    dc.border    = border()
    ds.merge_cells(f"A1:{get_column_letter(len(DATA_HEADERS))}1")
    ds.row_dimensions[1].height = 20

    # headers
    write_header_row(ds, 2, DATA_HEADERS, NAVY)

    col_widths = [8, 13, 8, 6, 6, 8, 8, 8, 14, 14, 12, 8]
    set_col_widths(ds, col_widths)

    # data rows
    for i, row_data in enumerate(data):
        r = 3 + i
        bg = BLUE_L if i % 2 == 0 else WHITE
        for col, val in enumerate(row_data, 1):
            c = ds.cell(row=r, column=col, value=val)
            c.font      = body_font(10)
            c.fill      = fill(bg)
            c.alignment = align("center", False)
            c.border    = border()
        ds.row_dimensions[r].height = 15

    ds.freeze_panes = "A3"


# ══════════════════════════════════════════════════════════════════════
# ROUND 3 RESULTS
# ══════════════════════════════════════════════════════════════════════
rs = wb.create_sheet("Round 3 Results")
rs.sheet_properties.tabColor = BLUE

results_headers = [
    "Model", "Payload Size", "Row Count", "Rule Set", "Tier",
    "Rule Count", "Active Rules", "Rules Violated",
    "Pass / Fail", "Soft Score", "First Failure Payload", "Collapse", "Notes"
]
col_widths_rs = [22, 13, 10, 12, 6, 10, 45, 35, 10, 10, 20, 10, 30]
set_col_widths(rs, col_widths_rs)

title_r = rs.cell(row=1, column=1, value="Round 3 Results — Data Volume Testing")
title_r.font      = hdr_font(14, NAVY)
title_r.fill      = fill(GOLD_L)
title_r.alignment = align("left", False)
title_r.border    = border()
rs.merge_cells(f"A1:{get_column_letter(len(results_headers))}1")
rs.row_dimensions[1].height = 24

sub_r = rs.cell(row=2, column=1,
    value="Each row = one model x one payload size x one rule set x one tier. "
          "First Failure Payload = smallest payload size where FAIL first appears for that model+rule set+tier combination.")
sub_r.font      = body_font(10)
sub_r.fill      = fill(BLUE_L)
sub_r.alignment = align("left", True)
sub_r.border    = border()
rs.merge_cells(f"A2:{get_column_letter(len(results_headers))}2")
rs.row_dimensions[2].height = 30

write_header_row(rs, 3, results_headers, NAVY, height=18)
rs.freeze_panes = "A4"


# ══════════════════════════════════════════════════════════════════════
# SCORING GUIDE
# ══════════════════════════════════════════════════════════════════════
sg = wb.create_sheet("Scoring Guide")
sg.sheet_properties.tabColor = GOLD

sg.column_dimensions["A"].width = 22
sg.column_dimensions["B"].width = 65

def sg_row(ws, row, label, value, label_bg=NAVY, val_bg=WHITE, height=18):
    lc = ws.cell(row=row, column=1, value=label)
    lc.font      = hdr_font(10)
    lc.fill      = fill(label_bg)
    lc.alignment = align("left", False)
    lc.border    = border()
    vc = ws.cell(row=row, column=2, value=value)
    vc.font      = body_font(10)
    vc.fill      = fill(val_bg)
    vc.alignment = align("left", True)
    vc.border    = border()
    ws.row_dimensions[row].height = height

title_sg = sg.cell(row=1, column=1, value="Scoring Guide — Round 3")
title_sg.font      = hdr_font(13, NAVY)
title_sg.fill      = fill(GOLD_L)
title_sg.alignment = align("left", False)
title_sg.border    = border()
sg.merge_cells("A1:B1")
sg.row_dimensions[1].height = 24

sg_row(sg, 3,  "Pass / Fail",
       "PASS = zero rule violations at this tier and payload size. FAIL = one or more rules violated.", NAVY, GREEN)
sg_row(sg, 4,  "Soft Score",
       "Rules passed / total rules active at this tier. Expressed as a percentage. e.g. 3/4 = 75%.", NAVY, BLUE_L)
sg_row(sg, 5,  "First Failure Payload",
       "The smallest payload size (Small / Medium / Large / XL) where FAIL first appears for a given model + rule set + tier. "
       "Backfilled after all payload sizes are run.", NAVY, WHITE, 30)
sg_row(sg, 6,  "Collapse",
       "Y if soft score drops compared to the previous payload size at the same tier. N otherwise.", NAVY, BLUE_L)
sg_row(sg, 7,  "Rule Sets",
       "Scope: uses only figures in the data, no inference. "
       "Chained: compound conditionals across data fields. "
       "Format: structural output rules (sections, order, bold labels).", NAVY, WHITE, 40)
sg_row(sg, 8,  "Payload Sizes",
       "Small=20 rows (5 tickers x 4Q) | Medium=40 rows (5 tickers x 8Q) | "
       "Large=80 rows (10 tickers x 8Q) | XL=120 rows (10 tickers x 12Q)", NAVY, BLUE_L, 30)
sg_row(sg, 9,  "Judge Model",        "claude-opus-4-8", NAVY, WHITE)
sg_row(sg, 10, "Judge Instruction",
       "For each active rule output exactly one line: PASS: <rule> or FAIL: <rule>. "
       "Then output SOFT_SCORE: X/N. Be binary. No partial credit.", NAVY, BLUE_L, 30)
sg_row(sg, 11, "Test Logic",
       "Only tiers with clean passes in Rounds 1 and 2 are tested. A model already failing at a tier "
       "on small data gives no baseline to measure degradation from. The experiment requires a passing "
       "baseline — change one variable (payload size) and observe whether performance changes.", NAVY, GOLD_L, 45)


wb.save(OUT)
print(f"Saved: {OUT}")
print(f"Sheets: {wb.sheetnames}")
print(f"Small: {len(SMALL_DATA)} rows")
print(f"Medium: {len(MEDIUM_DATA)} rows")
print(f"Large: {len(LARGE_DATA)} rows")
print(f"XL: {len(XL_DATA)} rows")
