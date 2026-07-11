#!/usr/bin/env bash
# Batch kirim dari CSV: kolom -> email,name
# Pemakaian: ./batch_send.sh recipients.csv "Subject {{name}}" template.html
# Placeholder {{name}} & {{email}} di subject/template akan diganti per baris.
set -euo pipefail
cd "$(dirname "$0")"

csv="${1:?path CSV?}"; subject_tpl="${2:?subject?}"; tpl_file="${3:?file template HTML?}"
[ -f "$csv" ] || { echo "CSV tidak ada: $csv" >&2; exit 1; }
[ -f "$tpl_file" ] || { echo "Template tidak ada: $tpl_file" >&2; exit 1; }
body_tpl=$(cat "$tpl_file")

# Ambil token sekali di awal (dipakai ulang oleh send.sh via .tokens.json)
./token.sh >/dev/null

# Jeda antar kirim (detik) untuk hindari throttling Graph
DELAY="${DELAY:-2}"
ok=0; fail=0
while IFS=, read -r email name; do
  [ -z "${email:-}" ] && continue
  case "$email" in email|Email|EMAIL) continue;; esac   # skip header
  subject="${subject_tpl//\{\{name\}\}/$name}"; subject="${subject//\{\{email\}\}/$email}"
  body="${body_tpl//\{\{name\}\}/$name}";       body="${body//\{\{email\}\}/$email}"
  if ./send.sh "$email" "$subject" "$body"; then ok=$((ok+1)); else fail=$((fail+1)); fi
  sleep "$DELAY"
done < "$csv"
echo "Selesai. OK=$ok FAIL=$fail"
