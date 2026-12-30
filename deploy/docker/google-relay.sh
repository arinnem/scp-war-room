#!/bin/sh
# Runs each time the container starts, before nginx. Turns the Google relay on only when both IDs are set.
set -eu
S="${GOOGLE_SHEET_ID:-}"; W="${GOOGLE_WEBAPP_ID:-}"
CONF=/etc/nginx/relay/google.conf; PAGE=/srv/www/dashboard/nguon.js
rm -f "$CONF"; sed -i 's/var QUA_MAY_CHU = true;/var QUA_MAY_CHU = false;/' "$PAGE"
if [ -z "$S$W" ]; then echo "Google relay: off"; exit 0; fi
for v in "$S" "$W"; do
  case "$v" in ''|*[!A-Za-z0-9_-]*) echo "Google relay: set both GOOGLE_SHEET_ID and GOOGLE_WEBAPP_ID, as plain IDs"; exit 1 ;; esac
done
R="$(awk '$1 == "nameserver" { print ($2 ~ /:/ ? "[" $2 "]" : $2) }' /etc/resolv.conf | tr '\n' ' ')"
sed -e "s/@SHEET_ID@/$S/g" -e "s/@WEBAPP_ID@/$W/g" -e "s/@RESOLVERS@/$R/" /etc/nginx/google-relay.conf > "$CONF"
sed -i 's/var QUA_MAY_CHU = false;/var QUA_MAY_CHU = true;/' "$PAGE"
grep -q 'var QUA_MAY_CHU = true;' "$PAGE"
echo "Google relay: on"
