#!/bin/bash
# Saves the CMS database to /opt/taxlycms/backups (readable by root only). Keeps 14 daily copies.
set -uo pipefail; umask 077
APP=${APP:-/root/CMS}; D=${ST:-/opt/taxlycms}/backups; mkdir -p "$D"
pid=$(ss -tlnpH "sport = :${CMS_PORT:-8000}" | grep -o 'pid=[0-9]*' | head -1 | cut -d= -f2)
[ -n "$pid" ] && U=$(tr '\0' '\n' < /proc/$pid/environ | sed -n 's/^DATABASE_URL=//p' | head -1)
[ -n "${U:-}" ] || U=$(cat "$APP/backend/.env" "$APP/.env" 2>/dev/null | sed -n 's/^DATABASE_URL=//p' | head -1 | tr -d "\"'")
[ -n "${U:-}" ] || { echo "Database address not found"; exit 1; }
F="$D/db-${1:-daily}-$(date +%Y%m%d-%H%M%S).dump"
pg_dump --format=custom --file="$F" "$U" 2>"$D/last-error" && [ -s "$F" ] || { rm -f "$F"; exit 1; }
ls -t "$D"/db-daily-*.dump 2>/dev/null | tail -n +15 | xargs -r rm -f
ls -t "$D"/db-before-update-*.dump 2>/dev/null | tail -n +6 | xargs -r rm -f
echo "Database saved: $F"
