import os
import re
import time
import csv
from pathlib import Path
import smtplib
import pandas as pd
from jinja2 import Template

from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders


# ========= SMTP (Ukraine.com.ua / mail.adm.tools) =========
SMTP_SERVER = "mail.adm.tools"
SMTP_PORT = 465  # SSL

SENDER_EMAIL = "deals@dealwire.tech"
SENDER_NAME = "DealWire"

# Set in Windows CMD:
#   set DEALWIRE_EMAIL_PASSWORD=your_password
SENDER_PASSWORD = os.getenv("DEALWIRE_EMAIL_PASSWORD")

DEFAULT_ATTACHMENTS = ["Deal of the Week.pdf", "dealwire_deals.xlsx", "weekly_trends.pdf"]

# Optional: set to 1 to see SMTP conversation in console
SMTP_DEBUG = int(os.getenv("DEALWIRE_SMTP_DEBUG", "0"))

# Optional: safety test mode (send only to one email)
# Example:
#   set DEALWIRE_TEST_EMAIL=your@email.com
TEST_EMAIL = os.getenv("DEALWIRE_TEST_EMAIL", "").strip()


EMAIL_REGEX = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")


def is_valid_email(email: str) -> bool:
    return bool(EMAIL_REGEX.match(email or ""))


def split_emails(cell: str) -> list:
    """
    Support cells like:
      "a@b.com"
      "a@b.com, c@d.com"
      "a@b.com; c@d.com"
    """
    if cell is None:
        return []
    raw = str(cell).strip()
    if not raw:
        return []
    parts = re.split(r"[;,]\s*|\s+\|\s+", raw)
    emails = [p.strip() for p in parts if p.strip()]
    return emails


def load_subscribers(csv_path: Path) -> pd.DataFrame:
    df = pd.read_csv(csv_path)
    df.columns = [str(c).strip().lower() for c in df.columns]

    required = {"name", "email"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(
            f"CSV missing required column(s): {', '.join(sorted(missing))}. "
            f"Found columns: {', '.join(df.columns)}"
        )

    df["name"] = df["name"].astype(str).fillna("").str.strip()
    df["email"] = df["email"].astype(str).fillna("").str.strip()
    df = df[df["email"] != ""].copy()
    return df


def load_template(template_path: Path) -> str:
    return template_path.read_text(encoding="utf-8")


def html_to_text_fallback(html: str) -> str:
    text = re.sub(r"<br\s*/?>", "\n", html, flags=re.IGNORECASE)
    text = re.sub(r"</p\s*>", "\n\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<.*?>", "", text)
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    return text or "Please view this email in an HTML-capable email client."


def attach_files(msg: MIMEMultipart, attachment_paths: list) -> None:
    for path in attachment_paths:
        if not path.exists() or not path.is_file():
            print(f"⚠️ Attachment not found, skipping: {path.name}")
            continue

        part = MIMEBase("application", "octet-stream")
        part.set_payload(path.read_bytes())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{path.name}"')
        msg.attach(part)


def create_email(
    sender_email: str,
    sender_name: str,
    recipient_email: str,
    subject: str,
    html_content: str,
    attachment_paths: list,
    reply_to: str = None
) -> MIMEMultipart:
    """
    MIME structure:
      multipart/mixed (body + attachments)
        multipart/alternative (text + html)
    """
    msg = MIMEMultipart("mixed")
    msg["Subject"] = subject
    msg["From"] = f"{sender_name} <{sender_email}>"
    msg["To"] = recipient_email
    if reply_to:
        msg["Reply-To"] = reply_to

    alt = MIMEMultipart("alternative")
    alt.attach(MIMEText(html_to_text_fallback(html_content), "plain", "utf-8"))
    alt.attach(MIMEText(html_content, "html", "utf-8"))
    msg.attach(alt)

    attach_files(msg, attachment_paths)
    return msg


def send_email_smtp_ssl(message: MIMEMultipart) -> tuple:
    """
    Send via SMTP SSL. Returns (success, error_message).
    """
    try:
        with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, timeout=60) as server:
            if SMTP_DEBUG:
                server.set_debuglevel(1)
            server.login(SENDER_EMAIL, SENDER_PASSWORD)
            server.send_message(message)
        return True, ""
    except Exception as e:
        return False, str(e)


def send_newsletter(
    csv_file: str,
    template_file: str,
    subject: str,
    delay_seconds: float = 0.5,
    reply_to: str = None
) -> None:
    if not SENDER_PASSWORD:
        raise RuntimeError(
            "Missing email password.\n"
            "On Windows CMD:\n"
            "  set DEALWIRE_EMAIL_PASSWORD=your_password\n"
            "Then run the script again."
        )

    csv_path = Path(csv_file).expanduser().resolve()
    template_path = Path(template_file).expanduser().resolve()

    if not csv_path.exists():
        raise FileNotFoundError(f"CSV not found: {csv_path}")
    if not template_path.exists():
        raise FileNotFoundError(f"Template not found: {template_path}")

    base_dir = csv_path.parent
    attachment_paths = [base_dir / a for a in DEFAULT_ATTACHMENTS]

    subscribers = load_subscribers(csv_path)
    html_template = load_template(template_path)
    template = Template(html_template)

    log_path = base_dir / "send_log.csv"

    print("DealWire Newsletter Sender (SMTP SSL)")
    print("=" * 60)
    print(f"SMTP server: {SMTP_SERVER}:{SMTP_PORT} (SSL)")
    print(f"From:        {SENDER_NAME} <{SENDER_EMAIL}>")
    print(f"CSV:         {csv_path}")
    print(f"Template:    {template_path}")
    print(f"Subject:     {subject}")
    if reply_to:
        print(f"Reply-To:    {reply_to}")
    print("Attachments:")
    for a in attachment_paths:
        print(f" - {a.name} ({'OK' if a.exists() else 'MISSING'})")

    if TEST_EMAIL:
        print(f"\n🧪 TEST MODE ON → Only sending to: {TEST_EMAIL}\n")
    else:
        print(f"\nSubscribers (rows): {len(subscribers)}\n")

    ok = 0
    fail = 0
    start = time.time()

    # prepare log file
    with open(log_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["timestamp", "name", "email", "status", "error"])

        for _, row in subscribers.iterrows():
            name = row["name"]
            emails = split_emails(row["email"])

            # If test mode is on, override recipient list
            if TEST_EMAIL:
                emails = [TEST_EMAIL]

            for email in emails:
                if not is_valid_email(email):
                    fail += 1
                    err = "Invalid email format"
                    print(f"✗ Skipping {email}: {err}")
                    writer.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), name, email, "SKIP", err])
                    continue

                try:
                    personalized_html = template.render(name=name)

                    message = create_email(
                        sender_email=SENDER_EMAIL,
                        sender_name=SENDER_NAME,
                        recipient_email=email,
                        subject=subject,
                        html_content=personalized_html,
                        attachment_paths=attachment_paths,
                        reply_to=reply_to
                    )

                    success, err = send_email_smtp_ssl(message)
                    if success:
                        ok += 1
                        print(f"✓ Sent to {name} ({email})")
                        writer.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), name, email, "SENT", ""])
                    else:
                        fail += 1
                        print(f"✗ Failed to {email}: {err}")
                        writer.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), name, email, "FAILED", err])

                except Exception as e:
                    fail += 1
                    err = str(e)
                    print(f"✗ Failed to {email}: {err}")
                    writer.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), name, email, "FAILED", err])

                time.sleep(delay_seconds)

            # If test mode is on, stop after first row
            if TEST_EMAIL:
                break

    elapsed = time.time() - start
    print("\nSummary")
    print("-" * 60)
    print(f"Sent:   {ok}")
    print(f"Failed: {fail}")
    print(f"Log:    {log_path}")
    print(f"Time:   {elapsed:.1f}s")


if __name__ == "__main__":
    # Put these files in the same folder:
    # - subscribers.csv
    # - newsletter_template.html
    # - attach1.pdf
    # - attach2.pdf
    #
    # Windows CMD examples:
    #   set DEALWIRE_EMAIL_PASSWORD=your_password
    #   set DEALWIRE_TEST_EMAIL=you@yourdomain.com   (optional safety test)
    #   set DEALWIRE_SMTP_DEBUG=1                    (optional)
    #
    # Run:
    #   python send_newsletter_smtp.py

    send_newsletter(
        csv_file="subscribers.csv",
        template_file="newsletter_template.html",
        subject="DealWire — Latest Funding & Deals",
        delay_seconds=0.7,
        reply_to="deals@dealwire.tech",
    )