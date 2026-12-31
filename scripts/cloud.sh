#!/usr/bin/env bash
# Makes a fresh Linux machine ready to work on this, such as a session of Claude Code on the web: the database that the tests
# want, and what npm installs. Safe to run again, and quick then. On your own computer use `docker compose up -d` instead.
set -euo pipefail
cd "$(dirname "$0")/.."

if [ "$(id -u)" != 0 ] || ! command -v pg_isready > /dev/null; then
  echo "This is for a machine on which you are root and PostgreSQL is installed (apt-get install postgresql)." >&2
  echo "Elsewhere: docker compose up -d, then npm ci." >&2
  exit 1
fi
# One after the other, when several repositories are made ready at once.
exec 9> /tmp/wordcanvas-setup.lock
flock 9
if ! pg_isready -q -h 127.0.0.1 -p 5432; then
  service postgresql start > /dev/null 9>&-
  for _ in $(seq 30); do pg_isready -q -h 127.0.0.1 -p 5432 && break; sleep 1; done
fi
as_postgres() { (cd / && su postgres -c "psql -qAt -c \"$1\""); }
as_postgres "ALTER USER postgres PASSWORD 'postgres'"
[ "$(as_postgres "SELECT 1 FROM pg_database WHERE datname = 'canvasword'")" = 1 ] || as_postgres "CREATE DATABASE canvasword"
exec 9>&-

# Written after npm has finished, with everything that packages do after their installation. `npm ci` takes it out again.
lock=$(git hash-object package-lock.json)
if [ "$(cat node_modules/.installed 2> /dev/null)" != "$lock" ]; then
  npm ci --no-audit --no-fund
  echo "$lock" > node_modules/.installed
fi

DATABASE_URL=postgres://postgres:postgres@127.0.0.1:5432/canvasword npx tsx backend/src/cli.ts migrate

# Without Redis the tests for several servers skip themselves. So do those for S3, which only CI runs.
redis=
if command -v redis-server > /dev/null; then
  redis-cli -p 6390 ping > /dev/null 2>&1 || redis-server --port 6390 --save "" --daemonize yes > /dev/null
  redis=" REDIS_URL=redis://127.0.0.1:6390"
fi

# The browser without a window that comes with Playwright. An installed Chrome isn't taken: the one on Claude's machines crashes when it prints.
shell() { find "${PLAYWRIGHT_BROWSERS_PATH:-$HOME/.cache/ms-playwright}" "$HOME/.cache/ms-playwright" /opt/pw-browsers \( -name chrome-headless-shell -o -name headless_shell \) -type f -not -path '*_as_downloaded*' 2> /dev/null | sort -V | tail -1; }
browser=$(shell || true)
if [ -z "$browser" ]; then
  npx playwright install --with-deps --only-shell chromium
  browser=$(shell || true)
fi
echo
echo "Ready. Before tests and checks:"
echo "  export DATABASE_URL=postgres://postgres:postgres@127.0.0.1:5432/canvasword$redis CHROMIUM_PATH=$browser"
