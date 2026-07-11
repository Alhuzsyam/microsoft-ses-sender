# Tutorial: Set Up a Dedicated Outlook Sender Account

This tutorial walks you through creating a **dedicated Outlook account** for sending
transactional email (OTP, notifications, receipts, invoices, renewal reminders) and wiring
it into this project.

Using a separate account keeps your sending identity isolated from your personal mailbox.

> **Use one dedicated account only.** Creating multiple accounts to get around the daily
> sending cap is against Microsoft's terms and leads to bans. One account comfortably covers
> low volume (under ~300/day).

## Part A: Create the new Outlook account

1. Go to <https://signup.live.com> (or Outlook.com and choose **Create free account**).
2. **Pick a new address** that matches your brand, for example
   `notif.yourbrand@outlook.com` or `noreply.yourbrand@outlook.com`. A recognizable name
   looks more legitimate to recipients and spam filters.
3. Set a **strong password**. Store it in a password manager, never in a plaintext file.
4. Fill in name, date of birth, and country (Indonesia).
5. Complete the captcha / human verification.
6. **Harden the account** (important for a sender):
   - Add a **recovery phone number** and **recovery email**.
   - Enable **two-factor authentication (2FA)**. This does not interfere with the Device
     Code Flow used here; API login still works.

## Part B: Warm up the account before using the API

A brand-new account that immediately sends via API is often flagged. For the first two to
three days, make it look human:

1. Sign in at **outlook.com** and send a few manual emails to Gmail/Outlook contacts, and
   reply back and forth.
2. Open the account on your phone if you can.
3. This builds a small reputation before automated sending begins.

## Part C: Connect the account to this project

The existing app registration (`batch-email`) already supports personal Microsoft accounts,
so you do **not** need to register a new app. Just authorize the new account.

1. Log in with the new account:

   ```bash
   cd /path/to/this/repo
   ./login.sh
   ```

   When the device code appears, open the shown URL, enter the code, and **sign in with the
   new account**. Approve the `Mail.Send` consent prompt.

2. Set the sender address in `.env`:

   ```bash
   SENDER=notif.yourbrand@outlook.com
   ```

3. Send a test:

   ```bash
   ./send.sh "you@gmail.com" "Test from new sender" "<p>Hello from the new sender.</p>"
   ```

   A successful send returns HTTP `202 Accepted`.

## Part D: Ramp up gradually

After warming up, do not jump straight to full volume:

- Day 1 of API sending: 10 to 20 emails.
- Increase gradually over several days toward your normal volume.
- Keep daily volume under the account cap (~300/day).

## Verification

- Send a test to a Gmail address and inspect the header **`Authentication-Results`**. SPF
  and DKIM should show `pass`.
- Send a test to an Outlook/Hotmail address and confirm it lands in the **Inbox**, not Junk.
  Sending from an @outlook.com identity to Outlook/Hotmail recipients usually lands in the
  inbox at low volume.

## Reminders

- The daily cap is roughly **300 recipients/day**, with up to **~100 recipients per message**.
- Keep a **fallback transport** (Amazon SES or Postmark) ready for critical email in case the
  account is ever throttled or locked. See `PRODUCTION_READINESS.md`.
- Never commit `.env`, `.tokens.json`, or any credentials. They are git-ignored.

## Next steps

- For full API usage (curl, Express.js), see `README.md`.
- For the complete setup walkthrough (app registration, permissions), see
  `batch-email-guide.md`.
- For turning this into a backend service (queue, retry, token storage), see
  `PRODUCTION_READINESS.md`.
