#!/bin/bash
# TaxlyCMS updater: takes the 'live' branch, backs up, installs, checks, and rolls back on failure.
set -uo pipefail
APP=${APP:-/root/CMS}; SRC=${SRC:-/opt/taxlycms/src}; ST=${ST:-/opt/taxlycms}; URL=${URL:-http://127.0.0.1:8000}
FILES="backend/app.py backend/auth.py backend/compliance.py backend/database.py backend/db_migrate.py backend/tenant_guard.py backend/practice.py backend/annual.py backend/portal.py backend/report_templates/director.docx backend/report_templates/audit.docx backend/report_templates/notice.docx backend/report_templates/shareholders.docx backend/report_templates/directors.docx backend/set_password.py frontend/index.html"
export GIT_TERMINAL_PROMPT=0 GIT_SSH_COMMAND="ssh -i $ST/key -o IdentitiesOnly=yes -o StrictHostKeyChecking=accept-new -o BatchMode=yes"
exec 9>"$ST/lock"; flock -n 9 || exit 0
say(){ echo "$(date '+%F %T') $*" | tee -a "$ST/update.log"; }
fetch(){ git -C "$SRC" fetch -q --depth 1 "$1" live 2>/dev/null; }
fetch "${REPO_SSH:-git@github.com:taxlyindia/CMS.git}" || fetch "${REPO_HTTPS:-https://github.com/taxlyindia/CMS.git}" || { [ "${1:-}" = now ] && say "Could not reach GitHub"; exit 1; }
NEW=$(git -C "$SRC" rev-parse FETCH_HEAD)
[ "$NEW" = "$(cat "$ST/last" 2>/dev/null)" ] && { [ "${1:-}" = now ] && say "Already up to date"; exit 0; }
git -C "$SRC" checkout -q -f "$NEW" || { say "Checkout failed"; exit 1; }

# 1. Never overwrite a file that was edited by hand on the server
for f in $FILES; do
  [ -f "$APP/$f" ] || continue
  h=$(sha256sum < "$APP/$f" | cut -d' ' -f1)
  grep -qs "$h" "$ST/installed" "$SRC/deploy/known.sha256" && continue
  [ "$h" = "$(sha256sum < "$SRC/$f" | cut -d' ' -f1)" ] && continue
  say "STOPPED: $f was changed on the server and is not in GitHub. Nothing was installed."; echo "$NEW" > "$ST/last"; exit 1
done

# 2. Find the running app
pid=$(ss -tlnpH "sport = :${CMS_PORT:-8000}" | grep -o 'pid=[0-9]*' | head -1 | cut -d= -f2)
[ -n "$pid" ] || { say "STOPPED: the app is not running on port ${CMS_PORT:-8000}"; exit 1; }
unit=${UNIT:-$(grep -oE '/system\.slice/[^/]+\.service$' /proc/$pid/cgroup | head -1 | sed 's#.*/##')}
[ -n "$unit" ] || { say "STOPPED: could not find the app's service"; exit 1; }
PY=$(tr '\0' '\n' < /proc/$pid/cmdline | head -1); case "$PY" in *python*) ;; *) PY=/usr/bin/python3;; esac
for f in "$SRC"/backend/*.py; do "$PY" -c "import ast,sys; ast.parse(open(sys.argv[1]).read())" "$f" || { say "STOPPED: $f has an error"; echo "$NEW" > "$ST/last"; exit 1; }; done
"$PY" -c 'import cryptography' 2>/dev/null || "$PY" -m pip install -q cryptography 2>/dev/null || "$PY" -m pip install -q --break-system-packages cryptography 2>/dev/null || say "Note: cryptography not installed, so a mailbox cannot be saved"
"$PY" -c 'import docx' 2>/dev/null || "$PY" -m pip install -q python-docx 2>/dev/null || "$PY" -m pip install -q --break-system-packages python-docx 2>/dev/null || say "Note: python-docx not installed, so Word reports will not work"
"$PY" -c 'import bcrypt, pyotp' 2>/dev/null || "$PY" -m pip install -q bcrypt pyotp 2>/dev/null || "$PY" -m pip install -q --break-system-packages bcrypt pyotp 2>/dev/null || say "Note: bcrypt/pyotp not installed"

# 3. Back up, install, restart
B="$ST/backups/code-$(date +%Y%m%d-%H%M%S)"; mkdir -p "$B"
"$SRC/deploy/backup_db.sh" before-update || say "Note: database backup did not run"
for f in $FILES; do mkdir -p "$B/$(dirname $f)"; [ -f "$APP/$f" ] && cp -p "$APP/$f" "$B/$f"; done
for f in $FILES; do mkdir -p "$APP/$(dirname $f)"; cp "$SRC/$f" "$APP/$f"; done
up(){ for i in $(seq 1 ${TRIES:-30}); do sleep 1; curl -fs -m 5 "$URL/api/setup/status" >/dev/null && [ "$(curl -s -m 5 -o /dev/null -w '%{http_code}' "$URL/api/companies")" = 401 ] && return 0; done; return 1; }
systemctl restart "$unit"
if up; then
  (cd "$SRC" && sha256sum $FILES) > "$ST/installed"; echo "$NEW" > "$ST/last"; say "INSTALLED ${NEW:0:7} ($unit)"
  ls -dt "$ST"/backups/code-* | tail -n +11 | xargs -r rm -rf
else
  for f in $FILES; do [ -f "$B/$f" ] && cp -p "$B/$f" "$APP/$f" || rm -f "$APP/$f"; done
  systemctl restart "$unit"; echo "$NEW" > "$ST/last"
  up && say "ROLLED BACK: the new version did not start; the old one is running" || say "PROBLEM: app is not answering. Code backup: $B"
  exit 1
fi
