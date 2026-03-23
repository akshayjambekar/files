"""
gmail_reader.py
Reads Chartink alert emails from Gmail using IMAP.
Extracts stock symbols from today's alerts.
"""

import imaplib
import email
from email.header import decode_header
from bs4 import BeautifulSoup
from datetime import datetime, date
import logging
import re
from config import GMAIL_ADDRESS, GMAIL_APP_PASS, BUY_SCANNER_NAME

log = logging.getLogger(__name__)


def connect_gmail():
    """Connect to Gmail via IMAP."""
    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com")
        mail.login(GMAIL_ADDRESS, GMAIL_APP_PASS)
        log.info("✅ Gmail connected successfully")
        return mail
    except Exception as e:
        log.error(f"❌ Gmail connection failed: {e}")
        return None


def decode_subject(msg):
    """Decode email subject line."""
    subject = ""
    for part, encoding in decode_header(msg["Subject"]):
        if isinstance(part, bytes):
            subject += part.decode(encoding or "utf-8", errors="ignore")
        else:
            subject += str(part)
    return subject


def extract_stock_from_body(body: str) -> str | None:
    """
    Extract stock symbol from Chartink email body.
    Chartink email format:
    - Stock name appears as a link in the email
    - Example: <a href="...">TATAPOWER</a>
    """
    try:
        # Try HTML parsing first
        soup = BeautifulSoup(body, "html.parser")

        # Chartink puts stock as a link inside the email
        # Look for all links and find uppercase stock symbols
        for a_tag in soup.find_all("a"):
            text = a_tag.get_text(strip=True).upper()
            # NSE symbols are uppercase letters, sometimes with &, -, numbers
            if re.match(r'^[A-Z0-9&\-]{2,20}$', text) and text not in [
                "VIEW ALL TRIGGERS", "VIEW ALL ALERTS", "CHARTINK",
                "UNSUBSCRIBE", "HERE", "CLICK"
            ]:
                return text

        # Fallback: search plain text for stock pattern
        # Look for lines with just a stock symbol (all caps, 2-20 chars)
        lines = soup.get_text().split("\n")
        for line in lines:
            line = line.strip()
            if re.match(r'^[A-Z0-9&\-]{2,20}$', line):
                return line

    except Exception as e:
        log.warning(f"HTML parsing failed, trying plain text: {e}")

    # Plain text fallback
    try:
        lines = body.split("\n")
        for line in lines:
            line = line.strip()
            if re.match(r'^[A-Z0-9&\-]{2,20}$', line):
                return line
    except:
        pass

    return None


def get_email_body(msg) -> str:
    """Extract body text from email message."""
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            if content_type == "text/html":
                try:
                    body = part.get_payload(decode=True).decode("utf-8", errors="ignore")
                    break
                except:
                    pass
            elif content_type == "text/plain" and not body:
                try:
                    body = part.get_payload(decode=True).decode("utf-8", errors="ignore")
                except:
                    pass
    else:
        try:
            body = msg.get_payload(decode=True).decode("utf-8", errors="ignore")
        except:
            pass
    return body


def read_todays_signals() -> list[dict]:
    """
    Read all Chartink alert emails from today.
    Returns list of dicts with symbol and time.
    """
    mail = connect_gmail()
    if not mail:
        return []

    signals = []

    try:
        mail.select("inbox")

        # Search for emails from Chartink today
        today_str = date.today().strftime("%d-%b-%Y")
        search_criteria = f'(FROM "alerts@chartink.com" SINCE "{today_str}")'
        #from datetime import timedelta
        #test_date = date.today() - timedelta(days=3)
        #today_str = test_date.strftime("%d-%b-%Y")
        #search_criteria = f'(FROM "alerts@chartink.com" SINCE "{today_str}")'
        _, message_ids = mail.search(None, search_criteria)

        ids = message_ids[0].split()
        log.info(f"📧 Found {len(ids)} Chartink email(s) today")

        for msg_id in ids:
            try:
                _, msg_data = mail.fetch(msg_id, "(RFC822)")
                raw_email = msg_data[0][1]
                msg = email.message_from_bytes(raw_email)

                subject = decode_subject(msg)
                log.info(f"   Email: {subject}")

                # Check if this is from our BUY scanner
                if BUY_SCANNER_NAME.lower() not in subject.lower():
                    log.info(f"   Skipping — not from {BUY_SCANNER_NAME}")
                    continue

                # Extract email time
                email_date = msg.get("Date", "")
                try:
                    from email.utils import parsedate_to_datetime
                    email_time = parsedate_to_datetime(email_date)
                    time_str = email_time.strftime("%H:%M")
                except:
                    time_str = datetime.now().strftime("%H:%M")

                # Extract stock symbol
                body = get_email_body(msg)
                symbol = extract_stock_from_body(body)

                if symbol:
                    log.info(f"   ✅ Stock found: {symbol} (alert at {time_str})")
                    signals.append({
                        "symbol":     symbol,
                        "alert_time": time_str,
                        "scanner":    BUY_SCANNER_NAME,
                        "date":       date.today().strftime("%Y-%m-%d")
                    })
                else:
                    log.warning(f"   ⚠️ Could not extract stock from email")

            except Exception as e:
                log.warning(f"   Error processing email: {e}")
                continue

    except Exception as e:
        log.error(f"❌ Error reading Gmail: {e}")

    finally:
        try:
            mail.logout()
        except:
            pass

    # Remove duplicates (same stock triggered multiple times)
    seen = set()
    unique_signals = []
    for s in signals:
        if s["symbol"] not in seen:
            seen.add(s["symbol"])
            unique_signals.append(s)

    log.info(f"📡 Total unique signals today: {len(unique_signals)}")
    return unique_signals
