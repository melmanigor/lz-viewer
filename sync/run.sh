#!/usr/bin/env bash
# הרצה ידנית (כמו run.bat): שואל לפני הכנה של מייל פערים. הטיוטה נשמרת בתיקיית הטיוטות ב-Outlook.
cd "$(dirname "$0")"
python3 sync_schedule.py --no-open "$@"
read -r -p "Press Enter to close"
