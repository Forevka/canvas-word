#!/usr/bin/env bash
# Makes a fresh Linux machine ready to work on this, such as a session of Claude Code on the web: the database that the tests
# want, and what npm installs. Safe to run again, and quick then. On your own computer use `docker compose up -d` instead.
set -euo pipefail
cd "$(dirname "$0")/.."

if ! pg_isready -q -h 127.0.0.1 -p 5432; then
  service postgresql start > /dev/null
  for _ in $(seq 30); do pg_isready -q -h 127.0.0.1 -p 5432 && break; sleep 1; done
fi
as_postgres() { (cd / && su postgres -c "psql -qAt -c \"$1\""); }
as_postgres "ALTER USER postgres PASSWORD 'postgres'"
[ "$(as_postgres "SELECT 1 FROM pg_database WHERE datname = 'canvasword'")" = 1 ] || as_postgres "CREATE DATABASE canvasword"

# npm writes this file last, so it is as new as what is installed.
[ node_modules/.package-lock.json -nt package-lock.json ] || npm ci --no-audit --no-fund

DATABASE_URL=postgres://postgres:postgres@127.0.0.1:5432/canvasword npx tsx backend/src/cli.ts migrate

# Without Redis the tests for several servers skip themselves. So do those for S3, which only CI runs.
redis=
if command -v redis-server > /dev/null; then
  redis-cli -p 6390 ping > /dev/null 2>&1 || redis-server --port 6390 --save "" --daemonize yes > /dev/null
  redis=" REDIS_URL=redis://127.0.0.1:6390"
fi

browser=${CHROMIUM_PATH:-$(command -v google-chrome || true)}
[ -n "$browser" ] || { npx playwright install chromium; }
echo
echo "Ready. Before tests and checks:"
echo "  export DATABASE_URL=postgres://postgres:postgres@127.0.0.1:5432/canvasword$redis${browser:+ CHROMIUM_PATH=$browser}"
