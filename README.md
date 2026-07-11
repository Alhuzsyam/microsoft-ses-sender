# outlook-email-sender

Send emails from your own Microsoft / Outlook account using the **Microsoft Graph API**,
authenticated with OAuth 2.0 (Device Code Flow). No passwords in code. Works from plain
`curl`, shell scripts, or any backend such as **Express.js**.

For a full, step-by-step walkthrough (including screenshots-friendly prose), see
[`batch-email-guide.md`](./batch-email-guide.md).

## Features

- OAuth 2.0 Device Code Flow (log in once in the browser, reuse tokens)
- Automatic token refresh
- Single send and CSV-based batch send with `{{name}}` / `{{email}}` placeholders
- Pure `curl` under the hood, no heavy SDK required

## Repository layout

| File | Purpose |
|------|---------|
| `login.sh` | One-time browser login; saves tokens to `.tokens.json` |
| `token.sh` | Prints a valid access token (auto-refreshes) |
| `send.sh` | Sends a single email |
| `batch_send.sh` | Sends personalized emails from a CSV |
| `.env.example` | Config template (copy to `.env`) |
| `batch-email-guide.md` | Full tutorial / article |

## Prerequisites

- A Microsoft account (personal @outlook.com or work/school).
- `curl`, `bash`, and `python3` installed.
- An **App registration** in Microsoft Entra with:
  - Supported account types that include personal accounts
  - **Allow public client flows** = Yes
  - Delegated permissions: `Mail.Send` and `offline_access`

See [`batch-email-guide.md`](./batch-email-guide.md) for how to create the app registration.

## Setup

```bash
# 1. Configure
cp .env.example .env
# edit .env and set CLIENT_ID and SENDER

# 2. Log in once (opens a device-code prompt)
./login.sh
```

`.env`:

```bash
CLIENT_ID=your-application-client-id
TENANT=consumers          # "consumers" for personal accounts; tenant ID for work/school
SENDER=you@outlook.com
```

## Usage

### 1. Shell scripts

```bash
# Single email
./send.sh "someone@example.com" "Subject" "<p>Hello!</p>"

# Batch from CSV (columns: email,name)
./batch_send.sh recipients.csv "Hello {{name}}!" email.html

# Slow down if throttled
DELAY=5 ./batch_send.sh recipients.csv "Hello {{name}}!" email.html
```

### 2. Raw curl

First get an access token (the helper reads/refreshes `.tokens.json`):

```bash
TOKEN=$(./token.sh)
```

Then call the Graph `sendMail` endpoint. A success returns HTTP `202 Accepted`:

```bash
curl -i -X POST "https://graph.microsoft.com/v1.0/me/sendMail" \
  -H "Authorization: Bearer ${TOKEN}" \
  -H "Content-Type: application/json" \
  -d '{
    "message": {
      "subject": "Hello from curl",
      "body": { "contentType": "HTML", "content": "<p>Sent via Microsoft Graph.</p>" },
      "toRecipients": [
        { "emailAddress": { "address": "someone@example.com" } }
      ]
    },
    "saveToSentItems": true
  }'
```

### 3. Express.js

Install dependencies:

```bash
npm init -y
npm install express
```

`server.js` (Node 18+ has global `fetch`):

```js
const express = require("express");
const fs = require("fs");

const app = express();
app.use(express.json());

const CLIENT_ID = process.env.CLIENT_ID;
const TENANT = process.env.TENANT || "consumers";
const TOKEN_FILE = ".tokens.json";

// Exchange the stored refresh token for a fresh access token.
async function getAccessToken() {
  const tokens = JSON.parse(fs.readFileSync(TOKEN_FILE, "utf8"));
  const res = await fetch(
    `https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        grant_type: "refresh_token",
        client_id: CLIENT_ID,
        scope: "offline_access Mail.Send User.Read",
        refresh_token: tokens.refresh_token,
      }),
    }
  );
  const data = await res.json();
  if (!data.access_token) throw new Error("Token refresh failed: " + JSON.stringify(data));
  // Persist the rotated tokens for next time.
  fs.writeFileSync(TOKEN_FILE, JSON.stringify(data));
  return data.access_token;
}

// Send one email via Microsoft Graph.
async function sendMail({ to, subject, html }) {
  const token = await getAccessToken();
  const res = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      message: {
        subject,
        body: { contentType: "HTML", content: html },
        toRecipients: [{ emailAddress: { address: to } }],
      },
      saveToSentItems: true,
    }),
  });
  if (res.status !== 202) {
    throw new Error(`sendMail failed (${res.status}): ${await res.text()}`);
  }
}

// POST /send  { "to": "...", "subject": "...", "html": "..." }
app.post("/send", async (req, res) => {
  try {
    await sendMail(req.body);
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ ok: false, error: String(err) });
  }
});

app.listen(3000, () => console.log("Mailer API on http://localhost:3000"));
```

Run it and call the endpoint:

```bash
CLIENT_ID=your-application-client-id node server.js

curl -X POST http://localhost:3000/send \
  -H "Content-Type: application/json" \
  -d '{"to":"someone@example.com","subject":"Hi","html":"<p>Hello from Express</p>"}'
```

> **Note:** You must run `./login.sh` once beforehand so `.tokens.json` exists. The
> Express server reuses and refreshes that token; it never handles your password.

## Sending limits

Personal Outlook accounts allow roughly **300 recipients/day** and up to **~100
recipients per message**. Sending too fast returns HTTP `429` (throttled). For real
bulk/marketing volume, use your own domain with a dedicated provider (Amazon SES,
SendGrid, Mailgun, Azure Communication Services) and configure SPF, DKIM, and DMARC.

## Security

- Never commit `.env`, `.tokens.json`, or any credentials file. They are in `.gitignore`.
- The **Application (client) ID** is public and safe to share; refresh tokens are not.
- Revoke access anytime at <https://account.live.com/consent/Manage> (personal accounts)
  or by deleting the app registration in Entra.

## License

MIT
