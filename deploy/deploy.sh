#!/usr/bin/env bash
# Runs a commit's images on the demo's server. GitHub Actions calls it over SSH, with a key that
# can do nothing else, and sends two lines: the commit, and a token that can read the images.
# The input is checked here, because whoever has the key can send anything. What this prints
# is public.
set -Eeuo pipefail # -E: the ERR trap has to work inside functions too
trap '' PIPE HUP   # a lost connection must not stop a rollback halfway
umask 077
cd "$(dirname "$(readlink -f "$0")")"

images=(ghcr.io/forevka/wordcanvas-demo-server ghcr.io/forevka/wordcanvas-demo-web)
IFS= read -r -t 30 commit || true
IFS= read -r -t 30 token || true
[[ ${commit:-} =~ ^[0-9a-f]{40}$ ]] || { echo "the first line must be a full commit id" >&2; exit 2; }
[[ -n ${token:-} ]] || { echo "the second line must be a registry token" >&2; exit 2; }
exec < /dev/null

exec 9> .lock
flock -w 600 9 || { echo "another deployment is still running" >&2; exit 1; }

compose() { docker compose --env-file release.env "$@"; }
# Goes before what release.env says, which only ever names a commit that has worked.
use() { export TAG=$1; }
start() { compose up -d --wait --wait-timeout 180 backend web; }

touch release.env
previous=$(sed -n 's/^TAG=//p' release.env)

# The token goes into a directory of its own, and is gone when we are.
DOCKER_CONFIG=$(mktemp -d)
export DOCKER_CONFIG
trap 'rm -rf "$DOCKER_CONFIG"' EXIT
docker login ghcr.io -u github-actions --password-stdin <<< "$token" > /dev/null 2>&1 || { echo "the registry refused the token" >&2; exit 1; }
for image in "${images[@]}"; do docker pull -q "$image:$commit"; done

backup() {
  mkdir -p backups
  local file
  file="backups/$(date -u +%Y%m%dT%H%M%SZ).dump"
  compose exec -T postgres pg_dump --format=custom --no-owner -U wordcanvas wordcanvas > "$file.part" || { rm -f "$file.part"; return 1; }
  mv "$file.part" "$file"
  newest=$file
  find backups -name '*.dump' | grep -vxF -e "$(cat changed 2> /dev/null || true)" | sort | head -n -5 | xargs -r rm -f
}

# While the database may be ahead of the version that runs, `changed` names the last backup from
# before. It outlives this script, because the next attempt finds nothing left to migrate.
changed() { [[ -s changed ]] || echo "$newest" > changed; }

starting=
back() {
  trap - ERR
  set +e
  echo "deployment of $commit failed" >&2
  if [[ -n $starting ]]; then
    compose logs --tail 200 backend web > failed.log 2>&1
    echo "the containers' logs are in failed.log on the server" >&2
    if [[ -n $previous ]]; then
      echo "going back to $previous" >&2
      use "$previous"
      if start; then echo "$previous is running again" >&2; else echo "IT DID NOT START EITHER: the demo is down" >&2; fi
    else
      compose rm -sf backend web
    fi
  fi
  if [[ -n $previous && -s changed ]]; then
    echo "THE DATABASE MAY HAVE CHANGED, and then $previous may not be able to write to it: see \"Going back" >&2
    echo "to an earlier server version\" in docs/DEPLOY.md. The backup from before is $(cat changed)." >&2
    echo "After restoring it, delete the file \`changed\` next to deploy.sh." >&2
  fi
  exit 1
}

use "$commit"
trap back ERR
compose up -d --wait --wait-timeout 120 postgres
backup
# Each migration counts on its own, so when one fails, those before it stay.
output=$(compose run --rm --no-deps -T backend migrate) || { changed; back; }
if [[ $output == *" applied "* ]]; then changed; fi
echo "$output"
starting=1
start
trap - ERR
echo "TAG=$commit" > release.env.new
mv release.env.new release.env
# Not for the version before: that one works, but the database is still ahead of it.
[[ $commit == "$previous" ]] || rm -f changed

# Keep these images and the ones before them.
for image in "${images[@]}"; do
  docker image ls --format '{{.Repository}}:{{.Tag}}' "$image" \
    | grep -vxF -e "$image:$commit" -e "$image:${previous:-$commit}" | xargs -r docker image rm > /dev/null || true
done
echo "running $commit"
