#!/usr/bin/env bash
# Device Code Flow: login sekali, simpan token ke .tokens.json
# Pemakaian: ./login.sh
set -euo pipefail
cd "$(dirname "$0")"
[ -f .env ] && set -a && . ./.env && set +a

: "${CLIENT_ID:?set CLIENT_ID di .env}"
: "${TENANT:=consumers}"
SCOPE="offline_access Mail.Send User.Read"

# 1) Minta device code
resp=$(curl -s "https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/devicecode" \
  --data-urlencode "client_id=${CLIENT_ID}" \
  --data-urlencode "scope=${SCOPE}")

device_code=$(printf '%s' "$resp" | python3 -c 'import sys,json;print(json.load(sys.stdin)["device_code"])')
interval=$(printf '%s' "$resp" | python3 -c 'import sys,json;print(json.load(sys.stdin).get("interval",5))')
echo ">> $(printf '%s' "$resp" | python3 -c 'import sys,json;print(json.load(sys.stdin)["message"])')"

# 2) Polling sampai user approve di browser
while true; do
  sleep "$interval"
  tok=$(curl -s "https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/token" \
    --data-urlencode "grant_type=urn:ietf:params:oauth:grant-type:device_code" \
    --data-urlencode "client_id=${CLIENT_ID}" \
    --data-urlencode "device_code=${device_code}")
  err=$(printf '%s' "$tok" | python3 -c 'import sys,json;print(json.load(sys.stdin).get("error",""))')
  case "$err" in
    "")                 printf '%s' "$tok" > .tokens.json; echo ">> Login sukses. Token disimpan ke .tokens.json"; break ;;
    authorization_pending) continue ;;
    slow_down)          interval=$((interval+5)); continue ;;
    *) echo "ERROR: $err"; printf '%s\n' "$tok"; exit 1 ;;
  esac
done
