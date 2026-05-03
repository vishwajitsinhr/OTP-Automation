import os

# =========================
# Credentials (use env vars in real use)
# =========================
USERNAME = os.getenv("APP_USERNAME", "your_username")
PASSWORD = os.getenv("APP_PASSWORD", "your_password")

# =========================
# Application URL
# =========================
APP_URL = "https://your-app-url.com/login"

# =========================
# Outlook Configuration
# =========================
OUTLOOK_PARENT_FOLDER = "Automation Alerts"
OUTLOOK_OTP_FOLDER = "OTP Mails"
OTP_SUBJECT_KEYWORD = "Verification"

# =========================
# OTP Settings
# =========================
OTP_LENGTH = 6
OTP_RETRY_ATTEMPTS = 12
OTP_WAIT_SECONDS = 5