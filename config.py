"""
config.py
Fill in your details here before running the bot.
NEVER share this file with anyone.
"""

# ── Gmail Settings ────────────────────────────────────────────────────────────
GMAIL_ADDRESS   = "akshayjambekar04@gmail.com"       # your Gmail address
GMAIL_APP_PASS  = "cugf pbff sqkm qmbp"        # 16-digit app password

# ── Chartink Scanner Name ─────────────────────────────────────────────────────
BUY_SCANNER_NAME  = "Screen_Signal_Strike"     # exact name from email subject

# ── Capital Settings ──────────────────────────────────────────────────────────
TOTAL_CAPITAL     = 50000     # total paper trading capital
MAX_POSITIONS     = 3         # max stocks at one time
STOP_LOSS_PCT     = 3.0       # 3% stop loss
TARGET_PCT        = 6.0       # 6% target
MAX_HOLD_DAYS     = 5         # max days to hold before forced exit

# ── Schedule Settings ─────────────────────────────────────────────────────────
SIGNAL_CHECK_TIME  = "14:00"  # 2:00 PM - read Gmail, find signals
ENTRY_CHECK_TIME   = "09:30"  # 9:30 AM - check next day open prices
EXIT_CHECK_TIME    = "09:35"  # 9:35 AM - check BTST exits

# ── Excel File ────────────────────────────────────────────────────────────────
EXCEL_FILE = r"D:\\Paper Trading\\files\\paper_trades.xlsx"

# ── Logging ───────────────────────────────────────────────────────────────────
LOG_FILE = r"D:\\Paper Trading\\files\\bot.log"
