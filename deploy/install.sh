#!/bin/bash
# One-time setup of the TaxlyCMS updater and daily database backup. Run as root.
set -euo pipefail
ST=/opt/taxlycms; install -d -m 700 $ST $ST/backups
command -v git >/dev/null || { apt-get update -qq; apt-get install -y -qq git; }
[ -f $ST/key ] || ssh-keygen -q -t ed25519 -N '' -C taxlycms-server -f $ST/key
[ -d $ST/src/.git ] || git init -q $ST/src
git -C $ST/src fetch -q --depth 1 https://github.com/taxlyindia/CMS.git live && git -C $ST/src checkout -q -f FETCH_HEAD
chmod +x $ST/src/deploy/*.sh
unit(){ printf '%s\n' "$2" > /etc/systemd/system/$1; }
unit taxlycms-update.service $'[Unit]\nDescription=Install TaxlyCMS updates\n[Service]\nType=oneshot\nExecStart=/bin/bash -c "cp /opt/taxlycms/src/deploy/update.sh /opt/taxlycms/run.sh; exec bash /opt/taxlycms/run.sh"'
unit taxlycms-update.timer $'[Unit]\nDescription=Check for TaxlyCMS updates\n[Timer]\nOnBootSec=2min\nOnUnitInactiveSec=2min\n[Install]\nWantedBy=timers.target'
unit taxlycms-backup.service $'[Unit]\nDescription=TaxlyCMS database backup\n[Service]\nType=oneshot\nExecStart=/bin/bash /opt/taxlycms/src/deploy/backup_db.sh daily'
unit taxlycms-backup.timer $'[Unit]\nDescription=Daily TaxlyCMS database backup\n[Timer]\nOnCalendar=*-*-* 02:15:00\nPersistent=true\n[Install]\nWantedBy=timers.target'
systemctl daemon-reload
cp $ST/src/deploy/update.sh $ST/run.sh
bash $ST/run.sh now || true
systemctl enable -q --now taxlycms-update.timer taxlycms-backup.timer
echo; echo "Server key (safe to share, read-only use):"; cat $ST/key.pub
echo "SETUP FINISHED"
