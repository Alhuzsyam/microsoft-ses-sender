# Sending Batch Emails from Outlook with the Microsoft Graph API and curl

This guide walks you through building a small, dependency-light tool that sends emails
from your own Microsoft/Outlook account using the **Microsoft Graph API** and `curl`.

Instead of putting your password in a script (fragile and insecure), we use **OAuth 2.0
Device Code Flow**. You approve access once in your browser, and the tool receives a
token it can reuse for a long time.

> **Who this is for:** developers who want to send transactional or personal emails from
> their own mailbox. It is *not* intended for bulk/marketing blasts (see the
> [Deliverability](#deliverability-why-your-mail-lands-in-junk) section for why).

---

## What you'll build

| File | Purpose |
|------|---------|
| `.env` | Holds your client ID and sender address |
| `login.sh` | One-time browser login; saves tokens to `.tokens.json` |
| `token.sh` | Prints a valid access token (auto-refreshes when expired) |
| `send.sh` | Sends a single email |
| `batch_send.sh` | Sends personalized emails to a list of recipients |

**Requirements:** a Microsoft account, `curl`, `bash`, and `python3` (used only for safe
JSON handling).

---

## Step 1: Register an application in Microsoft Entra

The Graph API requires an app registration so Microsoft knows which client is asking for
access. This is a one-time, browser-based step.

1. Go to <https://entra.microsoft.com> and sign in.
2. Navigate to **Applications → App registrations → New registration**.
3. **Name:** anything, e.g. `batch-email`.
4. **Supported account types:** choose
   **"Accounts in any organizational directory and personal Microsoft accounts"**
   (or *"Personal accounts only"* if you will only ever use a consumer @outlook/@hotmail
   address).
5. **Redirect URI:** leave it **blank**. Device Code Flow does not need one.
6. Click **Register**.

On the **Overview** page, copy the **Application (client) ID**. You'll need it shortly.

### 1a. Enable public client flows

1. Open **Authentication** in the left menu.
2. Under **Settings** (or *Advanced settings* in the classic view), set
   **"Allow public client flows"** to **Yes / Enabled**.
3. **Save.**

This is mandatory for Device Code Flow.

### 1b. Add API permissions

1. Open **API permissions → Add a permission → Microsoft Graph → Delegated permissions**.
2. Add both:
   - `Mail.Send`
   - `offline_access`
3. **Save.**

For a personal account you do **not** need "Grant admin consent". You'll approve the
permissions yourself during login.

---

## Step 2: Configure the project

Create a `.env` file (never commit this to git):

```bash
# .env
CLIENT_ID=YOUR-APPLICATION-CLIENT-ID
TENANT=consumers          # "consumers" for personal accounts; tenant ID for work/school
SENDER=you@outlook.com
```

Add a `.gitignore` so secrets never leak:

```bash
printf '.env\n.tokens.json\n' > .gitignore
```

---

## Step 3: Log in once (Device Code Flow)

Create `login.sh`:

```bash
#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
[ -f .env ] && set -a && . ./.env && set +a

: "${CLIENT_ID:?set CLIENT_ID in .env}"
: "${TENANT:=consumers}"
SCOPE="offline_access Mail.Send User.Read"

# 1) Request a device code
resp=$(curl -s "https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/devicecode" \
  --data-urlencode "client_id=${CLIENT_ID}" \
  --data-urlencode "scope=${SCOPE}")

device_code=$(printf '%s' "$resp" | python3 -c 'import sys,json;print(json.load(sys.stdin)["device_code"])')
interval=$(printf '%s' "$resp" | python3 -c 'import sys,json;print(json.load(sys.stdin).get("interval",5))')
echo ">> $(printf '%s' "$resp" | python3 -c 'import sys,json;print(json.load(sys.stdin)["message"])')"

# 2) Poll until the user approves in the browser
while true; do
  sleep "$interval"
  tok=$(curl -s "https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/token" \
    --data-urlencode "grant_type=urn:ietf:params:oauth:grant-type:device_code" \
    --data-urlencode "client_id=${CLIENT_ID}" \
    --data-urlencode "device_code=${device_code}")
  err=$(printf '%s' "$tok" | python3 -c 'import sys,json;print(json.load(sys.stdin).get("error",""))')
  case "$err" in
    "")                    printf '%s' "$tok" > .tokens.json; echo ">> Login OK. Tokens saved to .tokens.json"; break ;;
    authorization_pending) continue ;;
    slow_down)             interval=$((interval+5)); continue ;;
    *) echo "ERROR: $err"; printf '%s\n' "$tok"; exit 1 ;;
  esac
done
```

Run it:

```bash
chmod +x login.sh
./login.sh
```

You'll see a message like:

```
>> To sign in, use a web browser to open the page https://www.microsoft.com/link
   and enter the code XXXXXXXX to authenticate.
```

Open the URL, enter the code, sign in, and **accept** the permission prompt. The script
then saves your tokens automatically.

---

## Step 4: Get a fresh access token

Access tokens expire after ~1 hour, but the saved **refresh token** lets us get new ones
without logging in again. Create `token.sh`:

```bash
#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
[ -f .env ] && set -a && . ./.env && set +a
: "${CLIENT_ID:?set CLIENT_ID in .env}"
: "${TENANT:=consumers}"
[ -f .tokens.json ] || { echo "Not logged in. Run ./login.sh first." >&2; exit 1; }

refresh=$(python3 -c 'import json;print(json.load(open(".tokens.json"))["refresh_token"])')
new=$(curl -s "https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/token" \
  --data-urlencode "grant_type=refresh_token" \
  --data-urlencode "client_id=${CLIENT_ID}" \
  --data-urlencode "scope=offline_access Mail.Send User.Read" \
  --data-urlencode "refresh_token=${refresh}")

if printf '%s' "$new" | python3 -c 'import sys,json;d=json.load(sys.stdin);exit(0 if "access_token" in d else 1)'; then
  printf '%s' "$new" > .tokens.json
  python3 -c 'import json;print(json.load(open(".tokens.json"))["access_token"])'
else
  echo "Refresh failed, log in again: ./login.sh" >&2
  printf '%s\n' "$new" >&2
  exit 1
fi
```

---

## Step 5: Send a single email

Create `send.sh`:

```bash
#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
[ -f .env ] && set -a && . ./.env && set +a

to="${1:?recipient?}"; subject="${2:?subject?}"; body="${3:?body?}"
token=$(./token.sh)

# Build JSON safely with python (avoids escaping bugs)
payload=$(TO="$to" SUBJECT="$subject" BODY="$body" python3 - <<'PY'
import json, os
msg = {
  "message": {
    "subject": os.environ["SUBJECT"],
    "body": {"contentType": "HTML", "content": os.environ["BODY"]},
    "toRecipients": [{"emailAddress": {"address": os.environ["TO"]}}],
  },
  "saveToSentItems": True,
}
print(json.dumps(msg))
PY
)

code=$(curl -s -o /dev/null -w '%{http_code}' -X POST \
  "https://graph.microsoft.com/v1.0/me/sendMail" \
  -H "Authorization: Bearer ${token}" \
  -H "Content-Type: application/json" \
  -d "$payload")

if [ "$code" = "202" ]; then
  echo "OK  -> $to"
else
  echo "FAIL($code) -> $to" >&2
  exit 1
fi
```

Send a test email to yourself:

```bash
chmod +x token.sh send.sh
./send.sh "you@outlook.com" "Test" "<p>Hello from Microsoft Graph!</p>"
```

A successful send returns HTTP **202 Accepted**.

---

## Step 6: Send a batch

Prepare a CSV, `recipients.csv`:

```csv
email,name
alice@example.com,Alice
bob@example.com,Bob
```

And an HTML template, `email.html`, using `{{name}}` and `{{email}}` placeholders:

```html
<p>Hi {{name}},</p>
<p>This message was sent to {{email}} via the Microsoft Graph API.</p>
<p>Best,<br>The Team</p>
```

Create `batch_send.sh`:

```bash
#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

csv="${1:?CSV path?}"; subject_tpl="${2:?subject?}"; tpl_file="${3:?HTML template file?}"
[ -f "$csv" ] || { echo "CSV not found: $csv" >&2; exit 1; }
[ -f "$tpl_file" ] || { echo "Template not found: $tpl_file" >&2; exit 1; }
body_tpl=$(cat "$tpl_file")

./token.sh >/dev/null   # refresh token once up front

DELAY="${DELAY:-2}"     # seconds between sends, to avoid throttling
ok=0; fail=0
while IFS=, read -r email name; do
  [ -z "${email:-}" ] && continue
  case "$email" in email|Email|EMAIL) continue;; esac   # skip header
  subject="${subject_tpl//\{\{name\}\}/$name}"; subject="${subject//\{\{email\}\}/$email}"
  body="${body_tpl//\{\{name\}\}/$name}";       body="${body//\{\{email\}\}/$email}"
  if ./send.sh "$email" "$subject" "$body"; then ok=$((ok+1)); else fail=$((fail+1)); fi
  sleep "$DELAY"
done < "$csv"
echo "Done. OK=$ok FAIL=$fail"
```

Run it:

```bash
chmod +x batch_send.sh
./batch_send.sh recipients.csv "Hello {{name}}!" email.html

# Slow it down if you hit throttling:
DELAY=5 ./batch_send.sh recipients.csv "Hello {{name}}!" email.html
```

---

## Sending limits

Personal Outlook accounts are rate-limited to protect against spam:

- Roughly **300 recipients per day**.
- Up to **~100 recipients per single message**.
- Sending too fast triggers temporary throttling (HTTP `429`).

Work/school (Microsoft 365) mailboxes have higher limits (~10,000 recipients/day) but
**prohibit bulk marketing** through Exchange Online.

---

## Deliverability: why your mail lands in junk

If test emails land in the **Junk/Spam** folder, it's usually *not* a bug. The message
was delivered by Microsoft's real servers with valid SPF/DKIM/DMARC for `outlook.com`.
Placement is about **reputation and content**, not your code. Common causes:

- A sudden switch to automated/API sending changes your normal pattern.
- "Test"-style content (short, generic bodies, many links, emoji) mimics spam.
- No prior interaction history between you and the recipient.
- Consumer @outlook.com addresses simply carry lower sending reputation.

**What helps:**

- Ask recipients to mark the message **"Not junk"** and add you as a contact.
- Write natural, human content; avoid link/image/emoji overload.
- **Warm up** slowly by starting with a handful of emails per day and increasing gradually.

**For real bulk/newsletter sending**, a personal Outlook account is the wrong tool. Use:

- **Your own domain** + a transactional provider (Amazon SES, SendGrid, Mailgun,
  Postmark, or Azure Communication Services).
- Configure **SPF, DKIM, and DMARC** for that domain.

The single biggest factor in deliverability is **owning a domain with proper
authentication**, not paying for a more expensive mailbox subscription.

---

## Security notes

- Never store passwords in scripts. This tool uses OAuth tokens instead.
- Keep `.env` and `.tokens.json` out of version control (`.gitignore`).
- The **Application (client) ID** is public and safe to share; refresh tokens are not.
- Revoke access anytime at <https://account.live.com/consent/Manage> (personal accounts)
  or by removing the app registration in Entra.

---

## Summary

You now have a small, portable toolkit that sends email from your own mailbox via the
Microsoft Graph API, authenticated with OAuth, no passwords in code, and reusable across
scripts and cron jobs. Keep the volume modest, write like a human, and move to a domain +
dedicated provider when you outgrow personal-account limits.
