#!/usr/bin/env bash
# Install or update the SCP pages on a Linux VM (Debian/Ubuntu or RHEL/Rocky/Alma), served by nginx.
#
#   sudo ./deploy/install.sh                                             # http, port 8080
#   sudo TLS_CERT=/path/fullchain.pem TLS_KEY=/path/key.pem ./deploy/install.sh   # https, port 8080
#   sudo PORT=9000 ./deploy/install.sh                                   # another port
#
# Safe to run again: after `git pull`, run it with the same settings to publish the new version.
set -euo pipefail

PORT="${PORT:-8080}"
TLS_CERT="${TLS_CERT:-}"
TLS_KEY="${TLS_KEY:-}"
SRC="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
WEB=/var/www/scp-war-room
CONF=/etc/nginx/conf.d/scp-war-room.conf
PAGES=(index.html dashboard gantt report dtxd-flow)   # the only things published; never .git, apps-script, docs, tests

die() { echo "ERROR: $*" >&2; exit 1; }
has() { command -v "$1" >/dev/null 2>&1; }

[ "$(id -u)" -eq 0 ] || die "run with sudo"
[[ "$PORT" =~ ^[0-9]+$ ]] && [ "$PORT" -ge 1 ] && [ "$PORT" -le 65535 ] || die "PORT must be 1-65535"
for p in "${PAGES[@]}"; do [ -e "$SRC/$p" ] || die "missing $SRC/$p"; done
if [ -n "$TLS_CERT$TLS_KEY" ]; then
  [ -r "$TLS_CERT" ] && [ -r "$TLS_KEY" ] || die "set both TLS_CERT and TLS_KEY to readable files"
  TLS_CERT="$(realpath "$TLS_CERT")"; TLS_KEY="$(realpath "$TLS_KEY")"
elif [ -f "$CONF" ] && grep -q 'ssl_certificate ' "$CONF"; then
  die "this server is already on https; pass TLS_CERT and TLS_KEY again (or delete $CONF to go back to http)"
fi

echo "==> Packages"
NEW_NGINX=""; has nginx || NEW_NGINX=1
if ! has nginx || ! has curl; then
  if has apt-get; then apt-get update -q && DEBIAN_FRONTEND=noninteractive apt-get install -y -q nginx curl
  elif has dnf; then dnf install -y nginx curl
  else die "install nginx and curl first, then run this again"; fi
fi
# Debian/Ubuntu: a fresh nginx also serves a welcome page on port 80. Turn it off; an nginx that was already here is left alone.
if [ -n "$NEW_NGINX" ] && [ -L /etc/nginx/sites-enabled/default ]; then rm /etc/nginx/sites-enabled/default; fi

echo "==> Pages -> $WEB"
rm -rf "$WEB.new"
install -d -m 755 "$WEB.new"
for p in "${PAGES[@]}"; do cp -r "$SRC/$p" "$WEB.new/"; done
chmod -R u=rwX,go=rX "$WEB.new"
rm -rf "$WEB.old"
if [ -d "$WEB" ]; then mv "$WEB" "$WEB.old"; fi
mv "$WEB.new" "$WEB"
rm -rf "$WEB.old"

echo "==> nginx on port $PORT"
if [ -f "$CONF" ]; then cp "$CONF" "$CONF.bak"; fi
SCHEME=http; SSL=""; CERT_LINES=""
if [ -n "$TLS_CERT" ]; then
  SCHEME=https; SSL=" ssl"
  CERT_LINES="
    ssl_certificate \"$TLS_CERT\";
    ssl_certificate_key \"$TLS_KEY\";
    ssl_protocols TLSv1.2 TLSv1.3;"
fi
cat > "$CONF" <<NGINX
# Written by deploy/install.sh; run that script again instead of editing here.
server {
    listen $PORT$SSL;
    server_name _;$CERT_LINES

    root $WEB;
    index index.html;
    charset utf-8;
    absolute_redirect off;   # keeps :$PORT (or a proxy's address) when /dashboard becomes /dashboard/

    add_header Cache-Control "no-cache" always;   # browsers re-check, so an update shows on the next reload
    add_header X-Content-Type-Options nosniff always;
    add_header X-Robots-Tag "noindex, nofollow" always;

    gzip on;
    gzip_types text/css application/javascript text/javascript text/csv;

    location ~ /\\. { deny all; }
    location / { try_files \$uri \$uri/ =404; }
}
NGINX
if ! nginx -t; then
  if [ -f "$CONF.bak" ]; then mv "$CONF.bak" "$CONF"; else rm -f "$CONF"; fi
  die "nginx refused the configuration; the previous one was put back"
fi
rm -f "$CONF.bak"

if has getenforce && [ "$(getenforce)" != Disabled ]; then   # RHEL family: let nginx use this port and folder
  has semanage || dnf install -y policycoreutils-python-utils
  semanage port -a -t http_port_t -p tcp "$PORT" 2>/dev/null || semanage port -m -t http_port_t -p tcp "$PORT"
  restorecon -R "$WEB"
fi

systemctl enable nginx
systemctl reload-or-restart nginx

echo "==> Firewall on this VM"
if has ufw && ufw status | grep -q '^Status: active'; then ufw allow "$PORT/tcp"
elif has firewall-cmd && firewall-cmd --state >/dev/null 2>&1; then
  firewall-cmd --permanent --add-port="$PORT/tcp"; firewall-cmd --reload
else echo "No active ufw or firewalld found, nothing to open here."; fi

echo "==> Check"
for path in / /dashboard/ /dashboard/cong.js /gantt/ /report/ /dtxd-flow/; do
  code="$(curl -ks --retry 5 --retry-connrefused --retry-delay 1 -o /dev/null -w '%{http_code}' "$SCHEME://127.0.0.1:$PORT$path" || true)"
  echo "$code $path"
  [ "$code" = 200 ] || die "$path did not answer 200; see: journalctl -u nginx, /var/log/nginx/error.log"
done
echo "Done. From another computer: $SCHEME://<VM name or IP>:$PORT/dashboard/?sheet=<PUBLIC_SHEET_ID>"
