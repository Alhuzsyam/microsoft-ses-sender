#!/usr/bin/env bash
# Cetak access_token yang valid ke stdout. Auto-refresh pakai refresh_token.
set -euo pipefail
cd "$(dirname "$0")"
[ -f .env ] && set -a && . ./.env && set +a
: "${CLIENT_ID:?set CLIENT_ID di .env}"
: "${TENANT:=consumers}"
[ -f .tokens.json ] || { echo "Belum login. Jalankan ./login.sh dulu." >&2; exit 1; }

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
  echo "Refresh gagal, login ulang: ./login.sh" >&2
  printf '%s\n' "$new" >&2
  exit 1
fi
