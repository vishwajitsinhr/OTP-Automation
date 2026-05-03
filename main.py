import time
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from config import USERNAME, PASSWORD, APP_URL
from otp_handler import get_latest_otp_from_outlook


def log(msg):
    print(f"[LOG] {msg}")


def enter_otp(driver, otp):
    if not otp:
        return

    log("Entering OTP...")

    otp_container = WebDriverWait(driver, 20).until(
        EC.visibility_of_element_located((By.ID, "otpContainerId"))
    )

    inputs = otp_container.find_elements(By.TAG_NAME, "input")

    if len(inputs) < 6:
        log("OTP fields not found")
        return

    for i, digit in enumerate(otp):
        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable(inputs[i])
        )
        inputs[i].send_keys(digit)
        time.sleep(0.2)

    driver.find_element(By.XPATH, "//button[@type='submit']").click()
    log("OTP Submitted")


def main():
    driver = webdriver.Firefox()
    driver.get(APP_URL)
    driver.maximize_window()

    try:
        # Login
        WebDriverWait(driver, 20).until(
            EC.visibility_of_element_located((By.ID, "inputUsername"))
        ).send_keys(USERNAME)

        driver.find_element(By.ID, "inputPassword").send_keys(PASSWORD)
        driver.find_element(By.ID, "loginBtn").click()

        log("Login submitted")

        time.sleep(3)

        # OTP Flow
        otp = get_latest_otp_from_outlook()
        enter_otp(driver, otp)

        time.sleep(5)

    except Exception as e:
        log(f"Error: {e}")

    finally:
        driver.quit()
        log("Session closed")


if __name__ == "__main__":
    main()