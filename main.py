import os
import re
import sys
import time
import logging
from datetime import datetime, timedelta
from urllib.parse import urlparse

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

    config = {
        "app_url": os.getenv("APP_URL", "").strip(),

        "username": os.getenv("APP_USERNAME", ""),
        "password": os.getenv("APP_PASSWORD", ""),

        "parent_folder": os.getenv(
            "OUTLOOK_PARENT_FOLDER",
            "Automation Alerts"
        ),

        "otp_folder": os.getenv(
            "OUTLOOK_OTP_FOLDER",
            "OTP Mails"
        ),

        "otp_subject": os.getenv(
            "OTP_SUBJECT_KEYWORD",
            "Verification"
        ),

        "otp_sender": os.getenv(
            "OTP_SENDER_EMAIL",
            ""
        ).strip().lower(),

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

        "otp_container_selector": os.getenv(
            "OTP_CONTAINER_SELECTOR",
            "#otpContainerId"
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

    return config


# ==========================================
# VALIDATION
# ==========================================

def validate_config(config):

    required = [
        "app_url",
        "username",
        "password",
        "otp_sender"
    ]

    missing = [
        key for key in required
        if not config[key]
    ]

    if missing:
        raise ValueError(
            "Missing required configuration: "
            + ", ".join(missing)
        )

    parsed_url = urlparse(config["app_url"])

    if (
        parsed_url.scheme != "https"
        or not parsed_url.hostname
    ):
        raise ValueError(
            "APP_URL must be a valid HTTPS URL"
        )


# ==========================================
# OUTLOOK CONNECTION
# ==========================================

def connect_outlook(config):

    logger.info("Connecting to Outlook...")

    outlook = win32com.client.Dispatch(
        "Outlook.Application"
    ).GetNamespace("MAPI")

    inbox = outlook.GetDefaultFolder(6)

    parent_folder = inbox.Folders[
        config["parent_folder"]
    ]

    otp_folder = parent_folder.Folders[
        config["otp_folder"]
    ]

    logger.info("Outlook folder connected")

    return otp_folder


# ==========================================
# OTP EXTRACTION
# ==========================================

def extract_otp(message_body, otp_length=6):

    pattern = rf"(?<!\d)\d{{{otp_length}}}(?!\d)"

    matches = re.findall(
        pattern,
        message_body or ""
    )

    if len(matches) == 1:
        return matches[0]

    return None


# ==========================================
# OTP RETRIEVAL
# ==========================================

def get_latest_otp_from_outlook(
    config,
    login_time
):

    otp_folder = connect_outlook(config)

    logger.info("Searching for verification email...")

    for attempt in range(
        config["otp_retry_attempts"]
    ):

        messages = otp_folder.Items

        messages.Sort(
            "[ReceivedTime]",
            True
        )

        for message in messages:

            try:

                if message.Class != 43:
                    continue

                if not message.UnRead:
                    continue

                received_time = message.ReceivedTime

                # Ignore emails received before login.
                # Small tolerance for clock differences.
                earliest_time = (
                    login_time - timedelta(seconds=5)
                )

                if (
                    received_time.replace(tzinfo=None)
                    < earliest_time
                ):
                    continue

                subject = str(
                    message.Subject or ""
                )

                if (
                    config["otp_subject"].lower()
                    not in subject.lower()
                ):
                    continue

                sender = str(
                    message.SenderEmailAddress or ""
                ).lower()

                if (
                    sender
                    != config["otp_sender"]
                ):
                    continue

                otp = extract_otp(
                    message.Body,
                    config["otp_length"]
                )

                if otp:

                    logger.info(
                        "Verification code retrieved"
                    )

                    return otp

            except Exception:

                logger.warning(
                    "Unable to process an Outlook message"
                )

        logger.info(
            "OTP not found. Checking again (%s/%s)",
            attempt + 1,
            config["otp_retry_attempts"]
        )

        if attempt < config["otp_retry_attempts"] - 1:
            time.sleep(
                config["otp_wait_seconds"]
            )

    raise TimeoutError(
        "No matching verification email received"
    )


# ==========================================
# SELENIUM LOGIN
# ==========================================

def login(driver, config):

    wait = WebDriverWait(driver, 20)

    logger.info("Opening application...")

    driver.get(config["app_url"])

    username_field = wait.until(
        EC.visibility_of_element_located(
            (
                By.CSS_SELECTOR,
                config["username_selector"]
            )
        )
    )

    password_field = wait.until(
        EC.visibility_of_element_located(
            (
                By.CSS_SELECTOR,
                config["password_selector"]
            )
        )
    )

    username_field.send_keys(
        config["username"]
    )

    password_field.send_keys(
        config["password"]
    )

    login_button = wait.until(
        EC.element_to_be_clickable(
            (
                By.CSS_SELECTOR,
                config["login_selector"]
            )
        )
    )

    # Capture time before submitting login.
    login_time = datetime.now()

    login_button.click()

    logger.info("Login form submitted")

    return login_time


# ==========================================
# ENTER OTP
# ==========================================

def enter_otp(driver, otp, config):

    if not otp or not otp.isdigit():
        raise ValueError(
            "Invalid verification code"
        )

    if len(otp) != config["otp_length"]:
        raise ValueError(
            "Incorrect OTP length"
        )

    wait = WebDriverWait(driver, 20)

    logger.info("Locating OTP fields...")

    otp_container = wait.until(
        EC.visibility_of_element_located(
            (
                By.CSS_SELECTOR,
                config["otp_container_selector"]
            )
        )
    )

    inputs = otp_container.find_elements(
        By.TAG_NAME,
        "input"
    )

    if len(inputs) != config["otp_length"]:
        raise RuntimeError(
            "Expected OTP input fields not found"
        )

    for index, digit in enumerate(otp):

        field = inputs[index]

        wait.until(
            EC.element_to_be_clickable(field)
        )

        field.send_keys(digit)

    logger.info("OTP entered successfully")

    submit_button = wait.until(
        EC.element_to_be_clickable(
            (
                By.CSS_SELECTOR,
                config["otp_submit_selector"]
            )
        )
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

    wait = WebDriverWait(driver, 20)

    wait.until(
        EC.visibility_of_element_located(
            (
                By.CSS_SELECTOR,
                selector
            )
        )
    )

    logger.info(
        "Authentication completed successfully"
    )

    return True


# ==========================================
# MAIN EXECUTION
# ==========================================

def main():

    driver = None

    try:

        config = get_config()

        validate_config(config)

        logger.info(
            "Starting OTP automation"
        )

        driver = webdriver.Firefox()

        driver.maximize_window()

        login_time = login(
            driver,
            config
        )

        otp = get_latest_otp_from_outlook(
            config,
            login_time
        )

        enter_otp(
            driver,
            otp,
            config
        )

        verified = verify_success(
            driver,
            config
        )

        if verified:

            logger.info(
                "Automation completed successfully"
            )

            return 0

        logger.warning(
            "OTP submitted, but authentication "
            "could not be confirmed"
        )

        return 2

    except (
        TimeoutException,
        TimeoutError,
        ValueError,
        RuntimeError
    ) as error:

        logger.error(
            "Automation failed: %s",
            type(error).__name__
        )

        return 1

    except Exception as error:

        logger.error(
            "Unexpected automation error: %s",
            type(error).__name__
        )

        return 1

    finally:

        if driver is not None:

            driver.quit()

        logger.info(
            "Browser session closed"
        )


if __name__ == "__main__":
    sys.exit(main())
