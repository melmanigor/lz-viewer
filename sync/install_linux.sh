#!/usr/bin/env bash
# התקנת סנכרון הלוז בלינוקס (Ubuntu 24.04 / Linux Mint 22). אפשר להריץ שוב בכל זמן: מעדכן ולא מוחק הגדרות.
set -e
DIR="$HOME/lz-sync"
URL="https://raw.githubusercontent.com/melmanigor/lz-viewer/main/sync"

echo "== 1/5 Installing Python and the Excel reader (asks for your Linux password)"
sudo apt-get update -qq
sudo apt-get install -y -qq python3 python3-openpyxl curl

echo "== 2/5 Downloading the sync files to $DIR"
mkdir -p "$DIR"
for f in sync_schedule.py mail_imap.py schedule_template.html README.md run.sh install_linux.sh; do
  curl -fsSL "$URL/$f" -o "$DIR/$f"
done
chmod +x "$DIR/run.sh" "$DIR/install_linux.sh"

echo "== 3/5 Site settings (viewer_config.json)"
if [ ! -s "$DIR/viewer_config.json" ]; then
  echo "On the Windows PC open viewer_config.json (in the sync folder) with Notepad,"
  echo "copy ALL the text, paste it here, then press Enter:"
  python3 -c '
import json, os, sys
buf = ""
with open("/dev/tty") as tty:
    for line in tty:
        buf += line
        try:
            d = json.loads(buf)
        except ValueError:
            continue
        if not all(k in d for k in ("supabase_url", "key", "admin_token")):
            sys.exit("This is not the right file. Run the installer again.")
        open(sys.argv[1], "w", encoding="utf-8").write(json.dumps(d, indent=1))
        os.chmod(sys.argv[1], 0o600)
        print("OK, saved.")
        break
' "$DIR/viewer_config.json"
fi

echo "== 4/5 Sign in to your work mailbox"
if [ ! -s "$DIR/mail_login.json" ]; then
  (cd "$DIR" && python3 sync_schedule.py --login --no-update)
else
  echo "Already signed in. (To sign in again: cd ~/lz-sync && python3 sync_schedule.py --login)"
fi

echo "== 5/5 Running every 30 minutes, 07:00-19:00"
RUN="cd \"$DIR\" && /usr/bin/python3 sync_schedule.py --auto --no-open >> \"$DIR/cron.log\" 2>&1"
( crontab -l 2>/dev/null | grep -v '# lz-sync' || true
  echo "*/30 7-18 * * * $RUN # lz-sync"
  echo "0 19 * * * $RUN # lz-sync" ) | crontab -

echo
echo "Installed. First run now (takes a minute):"
cd "$DIR" && python3 sync_schedule.py --auto --no-open --no-update
echo
echo "Done. Log: ~/Documents/לוז התקנות/log.txt"
