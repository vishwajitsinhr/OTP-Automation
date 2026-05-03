import time
import re
import win32com.client
from config import (
    OUTLOOK_PARENT_FOLDER,
    OUTLOOK_OTP_FOLDER,
    OTP_SUBJECT_KEYWORD,
    OTP_RETRY_ATTEMPTS,
    OTP_WAIT_SECONDS
)


def get_latest_otp_from_outlook():
    """
    Fetch latest unread 6-digit OTP from Outlook folder
    """
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)

    parent_folder = inbox.Folders[OUTLOOK_PARENT_FOLDER]
    otp_folder = parent_folder.Folders[OUTLOOK_OTP_FOLDER]

    for attempt in range(OTP_RETRY_ATTEMPTS):
        messages = otp_folder.Items
        messages.Sort("[ReceivedTime]", True)

        unread_messages = [
            msg for msg in messages
            if msg.UnRead and OTP_SUBJECT_KEYWORD in msg.Subject
        ]

        for msg in unread_messages:
            match = re.search(r"\b\d{6}\b", msg.Body)
            if match:
                otp = match.group(0)
                msg.UnRead = False
                print(f"✅ OTP Found: {otp}")
                return otp

        time.sleep(OTP_WAIT_SECONDS)

    print("⚠️ OTP not found")
    return None