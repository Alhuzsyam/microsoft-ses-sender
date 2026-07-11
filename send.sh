#!/usr/bin/env bash
# Kirim 1 email via Microsoft Graph.
# Pemakaian: ./send.sh "penerima@contoh.com" "Subject" "Isi body (HTML boleh)"
set -euo pipefail
cd "$(dirname "$0")"
[ -f .env ] && set -a && . ./.env && set +a

to="${1:?penerima?}"; subject="${2:?subject?}"; body="${3:?body?}"
token=$(./token.sh)

# Bangun JSON dengan python biar aman dari escaping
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
