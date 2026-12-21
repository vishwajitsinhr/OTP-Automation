import os
import re
import sys
import time
import logging
from datetime import datetime, timedelta
from urllib.parse import urlparse

from dotenv import load_dotenv
load_dotenv()

import win32com.client

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException


# ==========================================
# LOGGING
# ==========================================

logging.basicConfig(
    level=logging.INFO,
    format="[%(levelname)s] %(message)s"
)

logger = logging.getLogger("OTPAutomation")


# ==========================================
# CONFIGURATION
# ==========================================

def get_config():
    return {
        "app_url": os.getenv("APP_URL", "").strip(),
        "username": os.getenv("APP_USERNAME", ""),
        "password": os.getenv("APP_PASSWORD", ""),

        "parent_folder": os.getenv("OUTLOOK_PARENT_FOLDER", "Automation Alerts"),
        "otp_folder": os.getenv("OUTLOOK_OTP_FOLDER", "OTP Mails"),

        "otp_subject": os.getenv("OTP_SUBJECT_KEYWORD", "Verification"),
        "otp_sender": os.getenv("OTP_SENDER_EMAIL", "").strip().lower(),

        "username_selector": os.getenv(
            "USERNAME_SELECTOR",
            "#inputUsername"
        ),
        "password_selector": os.getenv(
            "PASSWORD_SELECTOR",
            "#inputPassword"
        ),
        "login_selector": os.getenv(
            "LOGIN_SELECTOR",
            "#loginBtn"
        ),
        "continue_selector": os.getenv(
            "MFA_CONTINUE_SELECTOR",
            "//button[normalize-space()='Continue']"
        ),
        "otp_container_selector": os.getenv(
            "OTP_CONTAINER_SELECTOR",
            "ng-otp-input"
        ),
        "otp_submit_selector": os.getenv(
            "OTP_SUBMIT_SELECTOR",
            "button[type='submit']"
        ),
        "success_selector": os.getenv(
            "SUCCESS_SELECTOR",
            ""
        ),

        "otp_length": 6,
        "otp_retry_attempts": 12,
        "otp_wait_seconds": 5
    }


# ==========================================
# SELECTOR HELPER (CSS or XPath)
# ==========================================

def locator(selector):
    s = selector.strip()
    # Absolute XPath (/html/...), relative XPath (//...), parenthesized XPath ((//...))
    if s.startswith("/") or s.startswith("(/"):
        return (By.XPATH, s)
    return (By.CSS_SELECTOR, s)


def wait_for(driver, selector, condition, timeout=40):
    wait = WebDriverWait(driver, timeout)
    try:
        return wait.until(condition(locator(selector)))
    except TimeoutException:
        logger.error("Timed out waiting for selector: %s", selector)
        logger.error("Current URL: %s", driver.current_url)
        raise


# ==========================================
# VALIDATION
# ==========================================

def validate_config(config):
    required = ["app_url", "username", "password", "otp_sender"]
    missing = [k for k in required if not config[k]]

    if missing:
        raise ValueError(
            "Missing required configuration: " + ", ".join(missing)
        )

    parsed_url = urlparse(config["app_url"])
    if parsed_url.scheme != "https" or not parsed_url.hostname:
        raise ValueError("APP_URL must be a valid HTTPS URL")


# ==========================================
# OUTLOOK CONNECTION
# ==========================================

def connect_outlook(config):
    logger.info("Connecting to Outlook...")

    outlook = win32com.client.Dispatch(
        "Outlook.Application"
    ).GetNamespace("MAPI")

    inbox = outlook.GetDefaultFolder(6)

    parent_folder = inbox.Folders[config["parent_folder"]]
    otp_folder = parent_folder.Folders[config["otp_folder"]]

    logger.info("Outlook folder connected")
    return otp_folder


# ==========================================
# SENDER SMTP RESOLUTION
# ==========================================

def get_sender_smtp(message):
    try:
        sender = str(message.SenderEmailAddress or "").lower()
        if "@" in sender:
            return sender
        exchange_user = message.Sender.GetExchangeUser()
        if exchange_user:
            return str(exchange_user.PrimarySmtpAddress or "").lower()
    except Exception:
        pass
    return str(message.SenderEmailAddress or "").lower()


# ==========================================
# OTP EXTRACTION
# ==========================================

def extract_otp(message_body, otp_length=6):
    pattern = rf"(?<!\d)\d{{{otp_length}}}(?!\d)"
    matches = re.findall(pattern, message_body or "")
    if len(matches) == 1:
        return matches[0]
    return None


# ==========================================
# OTP RETRIEVAL
# ==========================================

def get_latest_otp_from_outlook(config, otp_trigger_time):
    otp_folder = connect_outlook(config)

    logger.info("Searching for verification email...")

    for attempt in range(config["otp_retry_attempts"]):
        messages = otp_folder.Items
        messages.Sort("[ReceivedTime]", True)

        for message in messages:
            try:
                if message.Class != 43:
                    continue

                # Prefer unread early; allow read on last 3 attempts
                if not message.UnRead and attempt < config["otp_retry_attempts"] - 3:
                    continue

                received_time = message.ReceivedTime
                earliest_time = otp_trigger_time - timedelta(seconds=30)

                if received_time.replace(tzinfo=None) < earliest_time:
                    continue

                subject = str(message.Subject or "")
                if config["otp_subject"].lower() not in subject.lower():
                    continue

                sender = get_sender_smtp(message)
                if sender != config["otp_sender"]:
                    continue

                otp = extract_otp(message.Body, config["otp_length"])
                if otp:
                    logger.info("Verification code retrieved")
                    return otp

            except Exception:
                logger.warning("Unable to process an Outlook message")

        logger.info(
            "OTP not found. Checking again (%s/%s)",
            attempt + 1,
            config["otp_retry_attempts"]
        )

        if attempt < config["otp_retry_attempts"] - 1:
            time.sleep(config["otp_wait_seconds"])

    raise TimeoutError("No matching verification email received")


# ==========================================
# SELENIUM LOGIN + MFA CONTINUE
# ==========================================

def login(driver, config):
    logger.info("Opening application...")
    driver.get(config["app_url"])
    logger.info("Current URL: %s", driver.current_url)

    # Hard 10-second wait: let the page fully reload/render
    logger.info("Waiting 10 seconds for page to fully load...")
    time.sleep(10)
    logger.info("10-second wait finished")

    # 1. Wait for document readyState to be complete (full reload)
    WebDriverWait(driver, 40).until(
        lambda d: d.execute_script("return document.readyState") == "complete"
    )
    logger.info("Document readyState is complete")

    # 2. Wait for Angular app shell to render
    WebDriverWait(driver, 40).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "app-login"))
    )
    logger.info("Login page shell rendered")

    # 3. Wait for username field to be visible and enabled
    logger.info("Waiting for username field: %s", config["username_selector"])
    username_field = wait_for(
        driver,
        config["username_selector"],
        EC.visibility_of_element_located
    )
    WebDriverWait(driver, 20).until(lambda d: username_field.is_enabled())
    logger.info("Username field is ready")

    # 4. Wait for password field to be visible and enabled
    logger.info("Waiting for password field: %s", config["password_selector"])
    password_field = wait_for(
        driver,
        config["password_selector"],
        EC.visibility_of_element_located
    )
    WebDriverWait(driver, 20).until(lambda d: password_field.is_enabled())
    logger.info("Password field is ready")

    # Small settle pause so Angular bindings attach
    time.sleep(1)

    username_field.clear()
    username_field.send_keys(config["username"])

    password_field.clear()
    password_field.send_keys(config["password"])

    logger.info("Username and password entered")

    logger.info("Waiting for login button: %s", config["login_selector"])
    login_button = wait_for(
        driver,
        config["login_selector"],
        EC.element_to_be_clickable
    )
    login_button.click()
    logger.info("Login form submitted — waiting for MFA page...")

    logger.info("Waiting for MFA Continue button: %s", config["continue_selector"])
    continue_button = wait_for(
        driver,
        config["continue_selector"],
        EC.element_to_be_clickable
    )

    otp_trigger_time = datetime.now()
    continue_button.click()
    logger.info("MFA 'Continue' clicked — OTP email triggered")

    return otp_trigger_time


# ==========================================
# ENTER OTP
# ==========================================

def enter_otp(driver, otp, config):
    if not otp or not otp.isdigit():
        raise ValueError("Invalid verification code")
    if len(otp) != config["otp_length"]:
        raise ValueError("Incorrect OTP length")

    logger.info("Locating OTP container: %s", config["otp_container_selector"])
    otp_container = wait_for(
        driver,
        config["otp_container_selector"],
        EC.presence_of_element_located
    )

    inputs = otp_container.find_elements(By.TAG_NAME, "input")
    logger.info("Found %s OTP inputs", len(inputs))

    if len(inputs) != config["otp_length"]:
        raise RuntimeError(
            f"Expected {config['otp_length']} OTP inputs, found {len(inputs)}"
        )

    for index, digit in enumerate(otp):
        field = inputs[index]
        WebDriverWait(driver, 10).until(EC.element_to_be_clickable(field))
        field.send_keys(digit)

    logger.info("OTP entered successfully")

    logger.info("Waiting for submit button: %s", config["otp_submit_selector"])
    submit_button = wait_for(
        driver,
        config["otp_submit_selector"],
        EC.element_to_be_clickable
    )
    submit_button.click()
    logger.info("Verification form submitted")


# ==========================================
# VERIFY SUCCESS
# ==========================================

def verify_success(driver, config):
    selector = config["success_selector"]

    if not selector:
        logger.warning(
            "SUCCESS_SELECTOR isn't configured. "
            "Submission succeeded, but login isn't verified."
        )
        return False

    logger.info("Waiting for success indicator: %s", selector)
    wait_for(driver, selector, EC.visibility_of_element_located)
    logger.info("Authentication completed successfully")
    return True


# ==========================================
# MAIN EXECUTION
# ==========================================

def main():
    driver = None

    try:
        config = get_config()
        validate_config(config)

        logger.info("Starting OTP automation")

        driver = webdriver.Firefox()
        driver.maximize_window()

        otp_trigger_time = login(driver, config)
        otp = get_latest_otp_from_outlook(config, otp_trigger_time)
        enter_otp(driver, otp, config)
        verified = verify_success(driver, config)

        if verified:
            logger.info("Automation completed successfully")
            return 0

        logger.warning(
            "OTP submitted, but authentication could not be confirmed"
        )
        return 2

    except (
        TimeoutException,
        TimeoutError,
        ValueError,
        RuntimeError
    ) as error:
        logger.error("Automation failed: %s: %s", type(error).__name__, error)
        return 1

    except Exception as error:
        logger.error(
            "Unexpected automation error: %s: %s",
            type(error).__name__,
            error
        )
        return 1

    finally:
        if driver is not None:
            driver.quit()
        logger.info("Browser session closed")


if __name__ == "__main__":
    sys.exit(main())
