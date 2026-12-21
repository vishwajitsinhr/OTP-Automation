---
name: outlook-otp-login-automation
description: Automate authorised OTP login testing with Selenium and classic Outlook.
version: 1.0.0
---

# Outlook OTP Login Automation

## Overview

This skill automates supported email-based OTP
login workflows for authorised QA testing.

It uses:

- Python
- Selenium WebDriver
- Mozilla Firefox
- Classic Microsoft Outlook
- Windows COM integration

## Requirements

The buyer must have:

- Windows
- Python 3
- Firefox
- Classic Outlook
- An accessible Outlook mailbox
- Permission to test the target application

## Instructions for the AI Agent

### Step 1: Validate the environment

Confirm that Python, Firefox and classic Outlook
are installed and available.

### Step 2: Confirm authorisation

Only run automation against applications and
mailboxes the user owns or is authorised to test.

### Step 3: Configure the workflow

Obtain the required configuration locally:

- Application URL
- Test-account credentials
- Outlook folder names
- Expected email sender
- Email subject keyword
- Login field selectors
- OTP field selectors
- Success verification selector

Never request credentials or OTP values in chat.

### Step 4: Install dependencies

Install packages from requirements.txt using
the buyer's local Python environment.

### Step 5: Request execution approval

Explain which application and Outlook folder
the automation will access.

Obtain the user's approval before starting.

### Step 6: Execute automation

Run main.py using the configured local environment.

### Step 7: Report the result

Report one of the following:

- Authentication successful
- OTP submitted but authentication unverified
- Automation failed

Never reveal passwords or OTP values.

## Security Requirements

- Never expose credentials.
- Never print OTP values.
- Never transmit OTP values externally.
- Only read approved Outlook folders.
- Do not bypass authentication.
- Do not store verification codes.
- Do not run against unauthorised accounts.

## Limitations

- Windows-only implementation.
- Requires classic Outlook.
- Requires Firefox.
- Supports six-digit OTP codes.
- Application selectors must be configured.
- Does not support SMS OTP delivery.

## Output

Return a concise status report without
sensitive authentication information.
