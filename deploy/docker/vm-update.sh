#!/usr/bin/env bash
# Run by the pipeline agent on the VM. Pulls the new image, restarts this app only, checks it, and goes back to the previous version if the check fails.
# It touches no other app on the VM: own container, port and folder.
#   APP_NAME, DEPLOY_DIR, HOST_PORT, IMAGE come from the pipeline; GOOGLE_SHEET_ID and GOOGLE_WEBAPP_ID are optional (Google relay).   Usage: vm-update.sh <tag>
set -euo pipefail
TAG="${1:?image tag missing}"; : "${APP_NAME:?}" "${DEPLOY_DIR:?}" "${HOST_PORT:?}" "${IMAGE:?}"
SRC="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"; ENV_FILE="$DEPLOY_DIR/.env"
mkdir -p "$DEPLOY_DIR"

DOCKER=(docker); docker info >/dev/null 2>&1 || DOCKER=(sudo -n -E docker)
healthy() { for _ in $(seq 1 "${TRIES:-30}"); do curl -fsS "http://127.0.0.1:$HOST_PORT/api/health" 2>/dev/null | grep -q "\"version\":\"$1\"" && return 0; sleep 2; done; return 1; }
up() {
  printf 'APP_NAME=%s\nHOST_PORT=%s\nIMAGE=%s\nIMAGE_TAG=%s\nGOOGLE_SHEET_ID=%s\nGOOGLE_WEBAPP_ID=%s\n' "$APP_NAME" "$HOST_PORT" "$IMAGE" "$1" "${GOOGLE_SHEET_ID:-}" "${GOOGLE_WEBAPP_ID:-}" > "$ENV_FILE"
  "${DOCKER[@]}" compose -p "$APP_NAME" --env-file "$ENV_FILE" -f "$DEPLOY_DIR/docker-compose.yml" up -d
}

# The port must be free or already ours. Check before changing anything, and say who holds it.
busy() { if command -v ss >/dev/null; then ss -ltnH "sport = :$HOST_PORT" | grep -q .; else (exec 3<>"/dev/tcp/127.0.0.1/$HOST_PORT") 2>/dev/null; fi; }
holder="$("${DOCKER[@]}" ps --filter "publish=$HOST_PORT" --format '{{.Names}} ({{.Image}})' | head -1)"
if [ "${holder%% *}" != "$APP_NAME" ] && busy; then
  echo "Port $HOST_PORT is already in use on $(hostname) by: ${holder:-a program outside Docker}"
  ss -ltnp "sport = :$HOST_PORT" || true
  echo "Ports in use on this machine: $(ss -ltnH 2>/dev/null | awk '{print $4}' | sed 's/.*://' | sort -nu | tr '\n' ' ')"
  echo "Nothing was changed. Free the port, or choose another hostPort in the pipeline."
  exit 1
fi

"${DOCKER[@]}" pull "$IMAGE:$TAG"
OLD="$(sed -n 's/^IMAGE_TAG=//p' "$ENV_FILE" 2>/dev/null | tail -1 || true)"
cp "$SRC/docker-compose.yml" "$DEPLOY_DIR/docker-compose.yml"
if up "$TAG" && healthy "$TAG"; then
  echo "OK: $APP_NAME is running version $TAG on port $HOST_PORT"
else
  "${DOCKER[@]}" logs "$APP_NAME" --tail 60 || true
  if [ -n "$OLD" ] && [ "$OLD" != "$TAG" ]; then
    echo "Version $TAG failed. Going back to $OLD."
    if up "$OLD" && healthy "$OLD"; then echo "$OLD is running again."; else echo "$OLD did not start either."; fi
  fi
  exit 1
fi
