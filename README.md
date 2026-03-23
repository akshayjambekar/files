# 🤖 Paper Trading Bot — Complete Setup Guide

## What This Bot Does

```
2:00 PM  → Reads your Gmail for Chartink alerts
         → Fetches live price of triggered stocks
         → Picks best stocks within ₹50,000 budget
         → Calculates Entry, SL (3%), Target (6%)
         → Updates paper_trades.xlsx

9:30 AM  → Checks if open positions hit SL or Target overnight
         → BTST exit if gapped up/down
         → Otherwise continues as positional
```

---

## Step 1 — Install Python Packages

```bash
pip install yfinance pandas openpyxl ta schedule beautifulsoup4
```

---

## Step 2 — Setup Gmail App Password

1. Go to **myaccount.google.com**
2. Security → 2-Step Verification (enable if not done)
3. Scroll down → **App Passwords**
4. Select app: **Mail** → Generate
5. Copy the **16-digit password**

---

## Step 3 — Fill in config.py

Open `config.py` and update:

```python
GMAIL_ADDRESS   = "your_email@gmail.com"
GMAIL_APP_PASS  = "xxxx xxxx xxxx xxxx"   # 16-digit app password
BUY_SCANNER_NAME = "Screen_Signal_Strike"  # exact name from email
```

---

## Step 4 — First Run (Test)

```bash
cd trading_bot
python main.py
```

This creates `paper_trades.xlsx` and runs one cycle.

---

## Step 5 — Schedule Daily (2 Options)

### Option A — Keep Terminal Open
```bash
python main.py --schedule
```

### Option B — Windows Task Scheduler (Recommended)

**Task 1 — Morning (9:30 AM):**
- Program: `python`
- Arguments: `C:\path\to\trading_bot\main.py --morning`
- Trigger: Daily at 9:30 AM

**Task 2 — Afternoon (2:00 PM):**
- Program: `python`
- Arguments: `C:\path\to\trading_bot\main.py --afternoon`
- Trigger: Daily at 2:00 PM

---

## Files Explained

| File | Purpose |
|------|---------|
| `config.py` | Your credentials and settings (fill this first) |
| `main.py` | Master runner — run this |
| `gmail_reader.py` | Reads Chartink alert emails |
| `price_fetcher.py` | Gets live NSE prices via yfinance |
| `capital.py` | ₹50,000 budget logic + SL/Target calculation |
| `excel_writer.py` | Creates and updates Excel |
| `paper_trades.xlsx` | Your trading dashboard (auto-created) |
| `bot.log` | Daily activity log |

---

## Excel Sheets

| Sheet | What's In It |
|-------|-------------|
| **Dashboard** | Capital, P&L, Win Rate summary |
| **Trade Log** | Every trade with full details |
| **Open Positions** | Currently active trades |
| **Signal Log** | All Chartink alerts (even skipped ones) |

---

## Trade Logic

```
Capital per trade = ₹50,000 ÷ 3 = ₹16,667
Quantity          = ₹16,667 ÷ Live Price
Stop Loss         = Entry Price × 0.97  (3% below)
Target            = Entry Price × 1.06  (6% above)
Max Hold          = 5 trading days
```

---

## Exit Priority

```
1. Gap up above Target next morning → BTST exit ✅
2. Gap down below SL next morning   → BTST stop loss ❌
3. Target hit during day            → Exit ✅
4. SL hit during day                → Exit ❌
5. 5 days passed                    → Force exit
```

---

## Adding Your SELL Scanner Later (Phase 2)

In `config.py`, just add:
```python
SELL_SCANNER_NAME = "Your_Sell_Scanner_Name"
```

The bot is already structured to handle it!

---

## Troubleshooting

| Problem | Solution |
|---------|----------|
| Gmail login fails | Check App Password is correct, 2FA enabled |
| Stock price not found | yfinance may be slow, retry |
| Excel not updating | Check bot.log for errors |
| Wrong stock parsed | Share email screenshot for debugging |
