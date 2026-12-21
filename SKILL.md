---
name: outlook-otp-login-automation
description: Automates authorised OTP login flows using Selenium (Firefox) and classic Microsoft Outlook (via pywin32). Reads an OTP from a configured Outlook folder and enters it into an Angular OTP input, then submits the verification form.
version: 1.0.0
entrypoint: main.py
---

# Outlook OTP Login Automation

## Purpose

Automate an email-based OTP authentication workflow for an application
the user owns or is authorised to test. The script logs in with a
configured test account, triggers an MFA "Continue" action, retrieves
the verification email from a designated Outlook folder, extracts the
6-digit OTP, enters it into the app's OTP inputs, and submits the
verification form.

## Requirements

- Windows operating system (uses `win32com` / Outlook COM)
- Python 3.9+
- Mozilla Firefox (Selenium `webdriver.Firefox()`)
- Classic Microsoft Outlook, signed in to the mailbox that receives OTP mail
- Python packages: `selenium>=4.20,<5`, `pywin32>=306`, `python-dotenv>=1.0`
- OTP mailbox must contain `OUTLOOK_PARENT_FOLDER` -> `OUTLOOK_OTP_FOLDER` under Inbox
- `APP_URL` must be a valid HTTPS URL

## Permissions

### Requires

- Python 3.9+
- Selenium (`selenium>=4.20,<5`)
- pywin32 (`pywin32>=306`)
- python-dotenv (`python-dotenv>=1.0`)
- Mozilla Firefox
- Classic Microsoft Outlook
- Windows operating system

### Uses

- [x] Terminal / command line (runs `python main.py`, installs dependencies)
- [x] Browser (Firefox via Selenium)
- [x] Local files (reads `.env` on the buyer's machine)
- [ ] External services
- [ ] Network access beyond the configured `APP_URL`

### Does NOT

- Bundle Selenium, Firefox, or browser drivers — the buyer installs these.
- Hardcode credentials or OTPs.
- Send credentials, OTPs, or tokens to any external service.
- Access unrelated emails or folders.

## Inputs (Environment Variables - `.env`)

| Variable | Required | Description |
|---|---|---|
| `APP_URL` | yes | HTTPS login page URL (validated as HTTPS) |
| `APP_USERNAME` | yes | Authorised test-account username |
| `APP_PASSWORD` | yes | Authorised test-account password |
| `OUTLOOK_PARENT_FOLDER` | yes | Parent folder under Inbox (default `Automation Alerts`) |
| `OUTLOOK_OTP_FOLDER` | yes | OTP subfolder (default `OTP Mails`) |
| `OTP_SUBJECT_KEYWORD` | yes | Subject substring to match (default `Verification`) |
| `OTP_SENDER_EMAIL` | yes | Exact sender SMTP address to match (lowercased) |
| `USERNAME_SELECTOR` | no | CSS/XPath for username field (default `#inputUsername`) |
| `PASSWORD_SELECTOR` | no | CSS/XPath for password field (default `#inputPassword`) |
| `LOGIN_SELECTOR` | no | CSS/XPath for login button (default `#loginBtn`) |
| `MFA_CONTINUE_SELECTOR` | no | CSS/XPath for MFA Continue button (default XPath `//button[normalize-space()='Continue']`) |
| `OTP_CONTAINER_SELECTOR` | no | CSS/XPath for OTP input container (default `ng-otp-input`) |
| `OTP_SUBMIT_SELECTOR` | no | CSS/XPath for OTP submit button (default `button[type='submit']`) |
| `SUCCESS_SELECTOR` | no | CSS/XPath for post-login success indicator (default empty -> login not verified) |

Selectors may be CSS or XPath: values starting with `/` or `(/` are
treated as XPath; everything else as CSS.

## Fixed Parameters (in code)

- OTP length: `6`
- OTP polling: up to `12` attempts, `5` seconds apart
- Only unread OTP emails are considered for the first 9 attempts; the
  last 3 attempts also accept already-read emails
- Email must be received within `30s` before the MFA "Continue" click
- Login waits for `document.readyState == "complete"`, the `app-login`
  Angular shell, and visible/enabled username & password fields

## Supported Operations

1. Open `APP_URL` in Firefox and wait for the Angular login page to render.
2. Enter `APP_USERNAME` and `APP_PASSWORD` and click the login button.
3. Wait for the MFA "Continue" button and click it (this triggers the OTP email).
4. Connect to Outlook via COM and open the configured OTP folder.
5. Poll for an unread email matching `OTP_SENDER_EMAIL` and `OTP_SUBJECT_KEYWORD`.
6. Extract a single 6-digit OTP from the message body.
7. Enter each digit into the OTP inputs and submit the verification form.
8. Optionally verify success via `SUCCESS_SELECTOR`.

## Agent Instructions

1. Confirm the user is authorised to test the target application and
   access the OTP mailbox.
2. Verify all required dependencies (`selenium`, `pywin32`,
   `python-dotenv`, Firefox, classic Outlook) and required `.env`
   variables are present before running.
3. Ask the user to configure `APP_URL`, credentials, Outlook folder
   names, sender/subject filters, and selectors in `.env` (not in chat).
4. Never request passwords or OTPs in the conversation when secure local
   configuration is available.
5. Execute the automation only after the user explicitly approves the
   login operation.
6. Never print OTP values, passwords, or access tokens. Logging is limited
   to status messages.
7. Stop if authentication fails or no matching verification email is
   identified within the retry window.
8. Report the workflow outcome without exposing sensitive authentication
   information.

## Restrictions

- Use only authorised accounts and mailboxes.
- Do not access unrelated emails or folders.
- Do not bypass authentication controls.
- Do not store, log, or echo OTP codes, passwords, or tokens.
- Do not send credentials or OTPs to external services.
- Do not automatically retry failed verification submissions without
  user approval.
- Do not include a real `.env` in any shared archive - only `.env.example`.

## Output / Exit Codes

`main.py` returns an exit code and logs status lines:

- `0` - automation completed and login verified (via `SUCCESS_SELECTOR`)
- `1` - failure (timeout, validation error, Outlook error, runtime error)
- `2` - OTP submitted, but authentication could not be confirmed
  (`SUCCESS_SELECTOR` not set or not matched)

Status reported includes: login submission status, OTP retrieval status,
verification submission status, and error details without sensitive values.

## Usage

    pip install -r requirements.txt
    cp .env.example .env   # fill in real values
    python main.py
