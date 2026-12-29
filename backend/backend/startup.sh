#!/usr/bin/env sh
set -eu

mkdir -p /app/data /app/uploads

if [ ! -f /app/data/database.json ]; then
  cp /app/database.json /app/data/database.json
fi

export EDC_DB_FILE=/app/data/database.json
export EDC_UPLOAD_DIR=/app/uploads

node migrate-to-postgres.js
exec node server.js
