# Production Readiness

This document explains what it takes to move this project from a working prototype to a
backend-ready service for **transactional email** (OTP, notifications, receipts, invoices,
contract-renewal reminders).

It is written for the backend team. Read it before wiring the scripts in this repo into a
real service.

## Context and assumptions

- **Volume:** under 200 emails/day (well within a personal Outlook account's ~300/day cap).
- **Recipients:** majority are Outlook/Hotmail, which is why sending from an @outlook.com
  identity is attractive (intra-Microsoft delivery tends to land in the inbox at this volume).
- **Stack:** Node.js backend with a RabbitMQ queue already in place.
- **Transport:** Microsoft Graph API `sendMail`, authenticated with OAuth 2.0 Device Code
  Flow (no passwords stored).

## Current state: what the repo gives you

The scripts here (`login.sh`, `token.sh`, `send.sh`, `batch_send.sh`) are a **correct
prototype**. They prove the auth and send flow work, and they are safe to read as a
reference. They are **not** production infrastructure.

What is already fine:

- OAuth flow is correct (no password in code).
- Secrets are git-ignored (`.env`, `.tokens.json`, `auth.txt`).
- The Graph `sendMail` call is valid and verified working.

## Gaps to close before backend use

### 1. Token storage and refresh locking (CRITICAL)

The prototype stores tokens in a local file, `.tokens.json`. This breaks in a real backend:

- **Multi-instance:** several workers/pods cannot share a local file.
- **Rotating refresh token:** every refresh invalidates the previous refresh token. If two
  workers refresh at the same time, one of them wins and the others are logged out. This is
  a race condition that can take down all senders at once.

**Required:**

- Store the token set in shared storage: **Redis, Postgres, MySQL, or a Secrets Manager**.
- Guard the refresh with a **distributed lock** (for example a Redis `SET NX` lock) so only
  one process refreshes at a time; others wait and re-read the new token.
- Refresh proactively (for example when the token has under 5 minutes of life left) rather
  than only on a 401.

### 2. RabbitMQ consumer (worker)

Replace the CLI scripts with a long-running consumer that:

- Reads a job from the queue, calls Graph `sendMail`, and acks only on success.
- Uses a **prefetch limit** to control concurrency (keep it low; see rate limits below).
- Routes permanent failures to a **dead-letter queue (DLQ)** for inspection.

Suggested job schema:

```json
{
  "messageId": "uuid-v4",
  "type": "otp | receipt | invoice | renewal_notice",
  "to": "user@example.com",
  "subject": "Your verification code",
  "html": "<p>...</p>",
  "meta": { "userId": "123" }
}
```

### 3. Retry, throttling, and backoff

Graph enforces rate limits and can throttle.

- On **HTTP 429** or **5xx:** requeue with **exponential backoff** (respect the
  `Retry-After` header when present). Do not ack.
- On **4xx** (bad request, invalid recipient): do **not** retry; send to DLQ and log.
- On **202:** success, ack the message.
- Cap retries (for example 5 attempts) before dead-lettering.

### 4. Idempotency

A queue can redeliver a job (worker crash, network blip). Without protection, a user can
get the same OTP or invoice twice.

- Use the `messageId` as an **idempotency key**.
- Before sending, check a short-lived store (Redis with TTL) for that key. If seen, skip.
- Record the key immediately after a successful send.

### 5. Fallback provider (recommended)

The single biggest risk of the Outlook approach is that the account can be **throttled,
locked, or suspended** by Microsoft, which would stop critical email entirely.

- Add a fallback transport (for example Amazon SES or Postmark) behind the same interface.
- If Graph returns a hard failure or the account is unavailable, route the job to the
  fallback instead of dead-lettering it.
- Because a queue already exists, this is a small addition: try primary, on failure publish
  to a fallback route.

### 6. Observability

- Log every send with `messageId`, `type`, recipient domain, result, and latency.
- Emit metrics: sent, failed, retried, dead-lettered, fallback-used.
- Alert on: rising failure rate, DLQ growth, and token-refresh failures (these signal the
  account needs re-authentication).

### 7. Security and secrets

- The **Application (client) ID** is public and safe to store in config.
- The **refresh token** is a live credential. Store it encrypted / in a secrets manager,
  never in a repo or plain file in production.
- Restrict who can read the token store.
- Scope the app registration to the minimum: `Mail.Send` and `offline_access` only.

## Operational runbook

### Initial login

Device Code Flow requires a one-time human step. An operator runs the login once and the
resulting token set is written to the shared token store (not a local file). Document who
owns this and where the token lives.

### Token revocation recovery

The refresh token can be invalidated by: a password change on the account, a Microsoft
security event, or an admin revoke. When this happens, all sends fail with an auth error.

- Detect it via the token-refresh failure alert.
- Recovery is a **manual re-login** (device code) by an operator, writing the new token to
  the store.
- Keep this procedure short and documented; treat it as a known operational task, not an
  incident.

### Account health

- Watch for `429` throttling as an early sign of hitting limits.
- Keep daily volume comfortably under the account cap (~300/day).
- Keep content natural and consistent to preserve inbox placement.

## Sending limits (personal Outlook)

- Roughly **300 recipients/day**.
- Up to **~100 recipients per message**.
- Bursty sending triggers temporary throttling (`429`).

If volume ever grows past a few hundred per day, revisit the transport choice: a personal
Outlook account is not designed for higher transactional volume, and a domain plus a
dedicated provider (Amazon SES, Postmark) becomes the right long-term backbone.

## Deliverability notes

Because most recipients are on Outlook/Hotmail, sending from an @outlook.com identity keeps
traffic inside Microsoft and generally lands in the inbox at low volume. For the minority on
other providers (Gmail, Yahoo), standard hygiene still applies: natural content, consistent
sending, and an unsubscribe link on non-critical messages.

## Readiness checklist

- [ ] Tokens stored in shared storage (Redis/DB/Secrets Manager), not a file
- [ ] Distributed lock around token refresh
- [ ] Proactive token refresh before expiry
- [ ] RabbitMQ consumer with prefetch limit and DLQ
- [ ] Retry with exponential backoff on 429/5xx; no retry on 4xx
- [ ] Idempotency keyed on `messageId`
- [ ] Fallback transport wired in
- [ ] Logging, metrics, and alerts in place
- [ ] Refresh token stored encrypted / in secrets manager
- [ ] Operator runbook for initial login and re-auth documented
- [ ] Daily volume monitored against the account cap

## Summary

The prototype in this repo is a correct reference, not a production service. The critical
work is **token storage with a refresh lock**; the rest (queue consumer, retry, idempotency,
fallback, observability) turns it into a reliable transactional sender. Given the low volume
and Outlook-heavy audience, this approach is viable as the primary path, provided a fallback
exists for the days the account is unavailable.
