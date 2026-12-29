#!/usr/bin/env bash
set -euo pipefail

BACKUP_DIR="${1:-$PWD/backups}"
mkdir -p "$BACKUP_DIR"
STAMP="$(date +%Y%m%d-%H%M%S)"

docker compose --env-file .env.production exec -T postgres \
  pg_dump -U edc_app -d edc -Fc > "$BACKUP_DIR/edc-$STAMP.dump"

echo "Backup created: $BACKUP_DIR/edc-$STAMP.dump"
