# -*- coding: utf-8 -*-
"""
לוז התקנות שבועי: מושך מ-Outlook את תכנית ההתקנות ואת מייל הסריאלים מברינקס,
מצליב ביניהם ופותח בדפדפן לוז שבועי מסודר.

הרצה רגילה (Windows עם Outlook פתוח):
    python sync_schedule.py

הרצה מקבצים מקומיים (לבדיקה, בלי Outlook):
    python sync_schedule.py --plan "תכנית התקנות.xlsx" --email-image screenshot.jpg
    python sync_schedule.py --plan "תכנית התקנות.xlsx" --email-html mail.html
"""
import argparse
import base64
import datetime as dt
import hashlib
import html
import json
import os
import re
import warnings
warnings.filterwarnings("ignore", message="Data Validation extension")
import sys
import tempfile
import webbrowser
from html.parser import HTMLParser
from pathlib import Path

# ---------------------------------------------------------------- הגדרות
# אפשר לשנות כאן בלי לגעת בשאר הקוד.
DAYS_BACK = 10                                   # כמה ימים אחורה לחפש מיילים
OUTLOOK_FOLDERS = ["Inbox"]                      # תיקיות לחיפוש. "Inbox" = תיבת הדואר הנכנס (כולל תתי-תיקיות)
PLAN_ATTACHMENT_KEYWORDS = ["תכנית התקנות", "תוכנית התקנות"]   # מילה בשם קובץ האקסל
PLAN_SENDER_KEYWORDS = ["zakuta", "זקוטה", "ariel", "אריאל"]   # אקסל מאריאל בשם אחר (למשל תוכנית ליום אחד) נבדק לפי התוכן
RESET_SENDER_KEYWORDS = PLAN_SENDER_KEYWORDS      # מי שולח בקשות "איפוס לכספות" (אריאל)
BRINKS_SUBJECT_KEYWORDS = ["סריאלים", "סיראלים", "סריאל", "סיראל"]   # מילה בנושא המייל של הסריאלים (גם בכתיב אחר)
BRINKS_SKIP_SUBJECT = ["פערים", "עדכון כספת ללקוח"]   # נושאים שמדלגים עליהם (תשובות למייל הפערים ולמייל הסריאלים שהוזנו ידנית)
BRINKS_SENDER_KEYWORDS = ["brinks", "ברינקס", "zarfati", "zakuta", "צרפתי"]   # מילה בכתובת או בשם השולח (ריק = כל שולח)
OUTPUT_DIR = Path.home() / "Documents" / "לוז התקנות"
# קריאת טבלה מתמונה דורשת מפתח API של Claude במשתנה הסביבה ANTHROPIC_API_KEY.
# אם המייל של ברינקס מכיל טבלה אמיתית (לא תמונה), לא צריך מפתח.
CLAUDE_MODEL = "claude-opus-5-5"
# מייל פערים: נפתח ב-Outlook כטיוטה לאישור שלך. שום דבר לא נשלח בלי שתלחץ "שלח".
GAPS_EMAIL_TO = "Ariel.Zakuta@brinksinc.com; Leonid.Rubinshtein@brinksinc.com"
PRINTER_EMAIL = "fq27pb359@hpeprint.com"           # מדפסת HP ePrint: טפסי סיור חתומים נשלחים אליה להדפסה
FORMS_SENDER = "forms@brinks.co.il"
FORMS_SUBJECT = "טופס סיור חתום"
FORMS_DAYS_BACK = 240                              # טפסי סיור מגיעים לפעמים חודשים לפני ההתקנה
GAPS_TASKS = ["התקנה", "החלפה"]        # סוגי משימות שנבדקים לפערים במייל
# ------------------------------------------------------------------------

HERE = Path(__file__).resolve().parent
TEMPLATE = HERE / "schedule_template.html"
EXCEL_EPOCH = dt.datetime(1899, 12, 30)


_HEB_RUN = re.compile(r"[\u0590-\u05FF][\u0590-\u05FF\s'\"\-]*[\u0590-\u05FF]|[\u0590-\u05FF]")


def con(msg):
    """חלון ה-cmd לא מציג עברית מימין לשמאל, אז הופכים כל רצף עברי כדי שייקרא נכון (רק בחלון, לא בקובץ הלוג)."""
    if os.name != "nt":   # בטרמינל של לינוקס עברית מוצגת נכון
        return str(msg)

    def flip(m):
        return m.group(0)[::-1]
    return _HEB_RUN.sub(flip, str(msg))


def log(msg):
    try:
        print(con(msg), flush=True)
    except Exception:
        pass  # pythonw (הרצה ברקע) אין חלון
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        with open(OUTPUT_DIR / "log.txt", "a", encoding="utf-8") as fh:
            fh.write(f"{dt.datetime.now():%d/%m %H:%M} {msg}\n")
    except Exception:
        pass


def show_box(title, body):
    """חלון הודעה רגיל של Windows (עם OK), שמראה רשימה ארוכה במלואה."""
    if os.name != "nt":
        log(f"[box] {title}\n{body}")
        return
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, body, title, 0x40 | 0x10000 | 0x40000 | 0x00100000 | 0x00080000)   # מידע, קדימה, למעלה, RTL
    except Exception:
        log(f"[box] {title}\n{body}")


def notify(title, body):
    """התראה בפינת המסך של Windows. אם לא אפשרי, חלון הודעה רגיל.
    אותה התראה בדיוק (אותה כותרת ואותו תוכן) מוצגת פעם אחת בלבד. רק פער חדש או משימת אילת חדשה יקפיצו שוב."""
    seen_path = OUTPUT_DIR / ".notified.json"
    key = hashlib.sha256(f"{title}\n{body}".encode("utf-8")).hexdigest()[:16]
    try:
        seen = json.loads(seen_path.read_text(encoding="utf-8"))
    except Exception:
        seen = {}
    if key in seen:
        log(f"[alert already shown {seen[key]}] {title}")
        return
    seen[key] = f"{dt.datetime.now():%d/%m %H:%M}"
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        seen_path.write_text(json.dumps(dict(list(seen.items())[-200:]), ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass
    if os.name != "nt":
        log(f"[alert] {title}: {body}")
        return
    import subprocess
    esc = lambda s: str(s).replace("'", "''").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    ps = ("[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] > $null;"
          "$x = New-Object Windows.Data.Xml.Dom.XmlDocument;"
          f"$x.LoadXml('<toast><visual><binding template=\"ToastGeneric\"><text>{esc(title)}</text><text>{esc(body)}</text></binding></visual></toast>');"
          "$app = '{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\\WindowsPowerShell\\v1.0\\powershell.exe';"
          "[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($app).Show([Windows.UI.Notifications.ToastNotification]::new($x))")
    try:
        subprocess.run(["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps],
                       check=True, timeout=20, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception:
        # בלי חלון הודעה כגיבוי: חלון כזה מחכה ל-OK, ואם הוא נפתח מאחורי חלונות אחרים הסקריפט נראה תקוע
        log(f"[alert] {title}: {body}")


# ================================================================ Outlook
def iter_folders(folder):
    yield folder
    for sub in folder.Folders:
        yield from iter_folders(sub)


MAIL_LOGIN = HERE / "mail_login.json"   # לינוקס: הכניסה לתיבת המייל (נוצר ב- --login). לא לשתף.
_MAILBOX = None


RUN_CMD = "run.bat" if os.name == "nt" else "~/lz-sync/run.sh"   # ההרצה הידנית (עם שאלות)


def mail_backend():
    """"outlook" ב-Windows עם Outlook, "imap" בלינוקס אחרי --login, אחרת None."""
    try:
        import win32com.client  # noqa: F401
        return "outlook"
    except ImportError:
        pass
    if MAIL_LOGIN.exists() or os.environ.get("LZ_MAIL_TEST_PASSWORD"):
        return "imap"
    return None


def outlook_available():
    return mail_backend() is not None


def outlook_app():
    """Outlook (Windows) או תיבת IMAP שמתנהגת כמוהו (לינוקס)."""
    global _MAILBOX
    kind = mail_backend()
    if kind == "outlook":
        import win32com.client
        return win32com.client.Dispatch("Outlook.Application")
    if kind == "imap":
        if _MAILBOX is None:
            import mail_imap
            _MAILBOX = mail_imap.Mailbox(MAIL_LOGIN, OUTPUT_DIR / ".mailcache", lookback_days=DAYS_BACK + 1, log=log,
                                          subject_days=FORMS_DAYS_BACK + 1)
        return _MAILBOX
    if os.name == "nt":
        sys.exit("Missing pywin32. Install with: pip install pywin32")
    sys.exit("Not signed in to the mailbox. Run: python3 sync_schedule.py --login")


def sender_text(item):
    """שם + כתובת השולח. בחשבון ארגוני הכתובת מגיעה לפעמים בצורה פנימית (/O=EXCHANGELABS/...), אז מבקשים גם את כתובת ה-SMTP."""
    parts = [getattr(item, "SenderName", "") or "", getattr(item, "SenderEmailAddress", "") or ""]
    try:
        eu = item.Sender.GetExchangeUser()
        if eu:
            parts.append(eu.PrimarySmtpAddress or "")
    except Exception:
        pass
    return " ".join(parts).lower()


def brinks_from_item(item, received, workdir, idx):
    images = []
    for i in range(item.Attachments.Count):
        a = item.Attachments.Item(i + 1)
        if (a.FileName or "").lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp")):
            p = workdir / f"brinks_{idx}_{i}_{a.FileName}"
            a.SaveAsFile(str(p))
            images.append(p)
    return {"html": item.HTMLBody or "", "images": images, "received": received, "subject": item.Subject or ""}


def pick_brinks(cands, workdir):
    """מבין המיילים עם "סריאלים לכספות": קודם מה שנשלח מברינקס, ובתוך זה מהחדש לישן.
    בוחרים את הראשון שיש בו טבלה שאפשר לקרוא. אם אין טבלה באף אחד, את החדש שיש בו תמונה."""
    if not cands:
        log(f"✗ No serials email (subject with " + " / ".join(BRINKS_SUBJECT_KEYWORDS) + f") in the last {DAYS_BACK} days")
        return None
    # תמיד המייל העדכני ביותר בשרשור "סריאלים לכספות" (כל תשובה של אלי מעדכנת את הטבלה).
    # השולח רק מכריע בין מיילים מאותה דקה.
    cands.sort(key=lambda c: (c[1], c[0]), reverse=True)
    log(f"  Found {len(cands)} serials emails:")
    for by_sender, received, item in cands[:6]:
        try:
            who = item.SenderName or ""
        except Exception:
            who = ""
        log(f"    {received:%d/%m %H:%M}  {who}  {'(Brinks)' if by_sender else ''}")
    with_image = None
    for idx, (by_sender, received, item) in enumerate(cands[:6]):
        b = brinks_from_item(item, received, workdir, idx)
        if rows_from_html(b["html"]):
            log(f"✓ Serials email: {b['subject']} (from {received:%d/%m %H:%M}), with table")
            # מיילים ישנים יותר בשרשור: רק כדי להשלים סריאל שחסר בחדש (לא מוסיפים מהם שורות)
            b["older_html"] = [c[2].HTMLBody or "" for c in cands[idx + 1:idx + 6]]
            b["older_tables"] = [(c[1], c[2]) for c in cands[idx + 1:idx + 6]]
            b["newer_html"] = [c[2].HTMLBody or "" for c in cands[:idx]]   # תשובות חדשות יותר בלי טבלה (רק טקסט)
            return b
        if b["images"] and not with_image:
            with_image = b
        log(f"  - {b['subject']} ({received:%d/%m %H:%M}): no table" + (f", {len(b['images'])} images" if b["images"] else ""))
    if with_image:
        log(f"✓ Serials email: {with_image['subject']} (from {with_image['received']:%d/%m %H:%M}), table is an image")
        return with_image
    log("✗ Found serials emails, but none has a table or an image")
    return None


def base_subject(subject):
    """הנושא בלי RE: / השב:"""
    return clean(REPLY_PREFIX.sub("", subject or ""))


def is_xlsx(a):
    return (a.FileName or "").lower().endswith((".xlsx", ".xlsm", ".xls"))


def is_plan_name(a):
    return any(k in (a.FileName or "") for k in PLAN_ATTACHMENT_KEYWORDS)


def pick_plan(cands, workdir, body_subjects=None):
    """התכנית מהמייל החדש ביותר, ועליה תוכניות של יום אחד (אריאל שולח לפעמים מייל רק עם יום ראשון).
    תוכנית של יום אחד קובעת רק את היום שלה, ושאר הימים נשארים מהתכנית המלאה.
    body_subjects: לכאן נכנסים הנושאים של מיילים שהתוכנית בגופם, כדי לזהות תשובה עליהם עם סריאלים.
    מחזיר (נתיב התכנית המלאה, רשימת קבצים של ימים בודדים מהישן לחדש)."""
    base, base_last, extras = None, "", []
    for n, (received, item) in enumerate(sorted(cands, key=lambda c: c[0], reverse=True)):
        atts = [item.Attachments.Item(i + 1) for i in range(item.Attachments.Count)]
        if not any(is_xlsx(a) for a in atts):
            body = item.HTMLBody or ""
            rows = None if rows_from_html(body) else plan_from_body(body, item.Subject or "", received)   # טבלה עם סריאלים: pick_brinks מטפל בה
            days = plan_days(rows) if rows else set()
            if not days or min(days) < received.date().isoformat() or (dt.date.fromisoformat(max(days)) - dt.date.fromisoformat(min(days))).days > 7:
                continue
            log(f"✓ Plan in the email text: {item.Subject} (from {received:%d/%m %H:%M}), {', '.join(d[8:] + '/' + d[5:7] for d in sorted(days))}")
            path = workdir / f"plan_{n}" / "תוכנית מגוף המייל.json"
            path.parent.mkdir(exist_ok=True)
            path.write_text(json.dumps(rows, ensure_ascii=False), encoding="utf-8")
            extras.append(path)
            if body_subjects is not None:
                body_subjects.add(base_subject(item.Subject))
            continue
        for i, a in enumerate(x for x in atts if is_xlsx(x)):
            folder = workdir / f"plan_{n}_{i}"   # לשני מיילים יכול להיות אותו שם קובץ
            folder.mkdir(exist_ok=True)
            path = folder / a.FileName
            a.SaveAsFile(str(path))
            try:
                rows = load_plan_rows(path)
                days = plan_days(rows)
            except (Exception, SystemExit) as ex:
                if is_plan_name(a) and not base:   # קובץ התכנית עצמו לא נקרא: השגיאה תופיע בהמשך, כרגיל
                    log(f"✓ Installation plan: {a.FileName} (email from {received:%d/%m %H:%M})")
                    base = (received, path)
                    base_last = "9999"
                else:
                    log(f"  - {a.FileName} ({received:%d/%m %H:%M}): not a plan ({ex})")
                continue
            if is_plan_name(a) and len(days) != 1:
                if not base:
                    log(f"✓ Installation plan: {a.FileName} (email from {received:%d/%m %H:%M})")
                    base, base_last = (received, path), max(days, default="")
                continue
            # יום אחד, או קובץ של אריאל בשם אחר: רק אם זה באמת לוז קרוב עם סוגי משימות
            if not days or (not is_plan_name(a) and (task_col(rows) < 0 or min(days) < received.date().isoformat() or
                            (dt.date.fromisoformat(max(days)) - dt.date.fromisoformat(min(days))).days > 7)):
                log(f"  - {a.FileName} ({received:%d/%m %H:%M}): not a plan for the coming days")
                continue
            if base and min(days) <= base_last:
                continue   # התכנית המלאה חדשה יותר וכבר כוללת את הימים האלה
            log(f"✓ Partial plan: {a.FileName} (email from {received:%d/%m %H:%M}), only {', '.join(d[8:] + '/' + d[5:7] for d in sorted(days))}")
            extras.append(path)
    if not base and not extras:
        log("✗ No email with the installation plan Excel in the last days")
    extras.reverse()
    return (base[1] if base else extras.pop(0) if extras else None), extras


def fetch_from_outlook(workdir: Path):
    """מחזיר (נתיב אקסל, קבצי אקסל של ימים בודדים, מידע על מייל ברינקס) מהמיילים האחרונים."""
    ns = outlook_app().GetNamespace("MAPI")
    since = dt.datetime.now() - dt.timedelta(days=DAYS_BACK)
    roots = []
    for name in OUTLOOK_FOLDERS:
        roots.append(ns.GetDefaultFolder(6) if name.lower() == "inbox" else ns.Folders.Item(1).Folders[name])

    plan_cands, brinks_cands, reply_cands = [], [], []  # (received, item)
    RESET_MAILS.clear()
    for root in roots:
        for folder in iter_folders(root):
            try:
                items = folder.Items
                items.Sort("[ReceivedTime]", True)  # מהחדש לישן
            except Exception:
                continue
            # בלי Restrict: פורמט התאריך שלו תלוי בהגדרות האזור של Windows (יום/חודש מול חודש/יום),
            # ובמחשב בעברית זה פספס מיילים חדשים. עוברים מהחדש לישן ועוצרים כשמגיעים לישן מדי.
            for item in items:
                try:
                    if getattr(item, "Class", None) != 43:  # 43 = MailItem
                        continue
                    rt = item.ReceivedTime
                except Exception:
                    continue
                received = dt.datetime(rt.year, rt.month, rt.day, rt.hour, rt.minute)
                if received < since:
                    break
                subject = item.Subject or ""
                sender = sender_text(item)
                atts = [item.Attachments.Item(i + 1) for i in range(item.Attachments.Count)]
                xl = [a for a in atts if is_xlsx(a)]
                # אריאל בלי אקסל: אולי התוכנית היא טבלה בגוף המייל. מייל הפערים מטופל בנפרד.
                own_path = any(k in subject for k in BRINKS_SKIP_SUBJECT)
                if any(is_plan_name(a) for a in xl) or (any(k in sender for k in PLAN_SENDER_KEYWORDS) and (xl or not own_path)):
                    plan_cands.append((received, item))
                if any(k in sender for k in RESET_SENDER_KEYWORDS) and not xl and not own_path and not any(k in subject for k in BRINKS_SUBJECT_KEYWORDS):
                    RESET_MAILS.append((received, item))
                # מייל הסריאלים. לא תשובות למייל הפערים שלך (גם בהן מופיע "סריאלים לכספות").
                if any(k in subject for k in BRINKS_SUBJECT_KEYWORDS) and not any(k in subject for k in BRINKS_SKIP_SUBJECT):
                    by_sender = not BRINKS_SENDER_KEYWORDS or any(k.lower() in sender for k in BRINKS_SENDER_KEYWORDS)
                    brinks_cands.append((by_sender, received, item))
                elif REPLY_PREFIX.match(subject) and any(k.lower() in sender for k in BRINKS_SENDER_KEYWORDS):
                    reply_cands.append((True, received, item))

    plan_path, plan_extra = pick_plan(plan_cands, workdir, body_subjects := set())
    # אלי יכול לענות עם הסריאלים ישר על המייל של אריאל, ואז הנושא הוא לא "סריאלים לכספות"
    brinks_cands += [c for c in reply_cands if base_subject(c[2].Subject) in body_subjects and rows_from_html(c[2].HTMLBody or "")]
    brinks = pick_brinks(brinks_cands, workdir)
    return plan_path, plan_extra, brinks


# ================================================================ Plan (Excel)
def load_plan_rows(path: Path, keep_days_back=21):
    if path.suffix == ".json":   # תוכנית שנלקחה מגוף המייל
        return json.loads(path.read_text(encoding="utf-8"))
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = None
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(max_row=5, values_only=True):
            if any(str(c or "").strip() == "שם אתר" for c in row):
                ws = sheet
                break
        if ws:
            break
    if ws is None:
        sys.exit("No sheet with a 'שם אתר' column in the plan file")

    def cv(v):
        if isinstance(v, dt.datetime):
            return (v - EXCEL_EPOCH).days
        if isinstance(v, dt.date):
            return (dt.datetime(v.year, v.month, v.day) - EXCEL_EPOCH).days
        return v

    rows = [[cv(c) for c in r] for r in ws.iter_rows(values_only=True)]
    header_idx = next(i for i, r in enumerate(rows) if any(str(c or "").strip() == "שם אתר" for c in r))
    cutoff = (dt.datetime.now() - dt.timedelta(days=keep_days_back) - EXCEL_EPOCH).days
    start = next((i for i, r in enumerate(rows) if i > header_idx and isinstance(r[0], int) and r[0] >= cutoff), header_idx + 1)
    return [rows[header_idx]] + rows[start:]


def plan_from_body(body, subject, received):
    """תוכנית שאריאל כתב כטבלה בגוף המייל, בלי קובץ. מחזיר שורות כמו באקסל, או None אם אין כזו.
    אם אין עמודת תאריך: התאריך מהנושא או מהטקסט ("27/12", או "יום ראשון" = הקרוב)."""
    if not re.match(r"^\s*(FW|FWD|הועבר)\s*:", subject, re.I):   # בתשובה: רק מה שמעל ההודעה המצוטטת
        body = re.split(r"(?i)>\s*(?:From|מאת)\s*:", body or "", maxsplit=1)[0]
    p = TableParser(); p.feed(body or "")
    text = subject + " " + re.sub(r"<[^>]+>", " ", re.sub(r"(?is)<(style|script|table)[^>]*>.*?</\1>", " ", body or ""))
    today, default = received.date(), None
    m = re.search(r"(?<![\d/.])(\d{1,2})[/.](\d{1,2})(?:[/.](\d{2,4}))?(?![\d/.])", text)
    if m:
        try:
            y = int(m.group(3) or today.year)
            default = dt.date(y + 2000 if y < 100 else y, int(m.group(2)), int(m.group(1)))
            if not m.group(3) and default < today - dt.timedelta(days=180):   # מייל מדצמבר על ינואר
                default = default.replace(year=default.year + 1)
        except ValueError:
            default = None
    if not default:
        m = re.search(r"(?:יום|ליום)\s+(ראשון|שני|שלישי|רביעי|חמישי|שישי)", text)
        if m:
            default = today + dt.timedelta(days=(DAYS_HE.index(m.group(1)) - today.weekday()) % 7)
    for grid in p.tables:
        h = next((i for i, r in enumerate(grid) if any(clean(c) in ("שם אתר", "שם האתר", "אתר") for c in r)), None)
        if h is None:
            continue
        header = ["שם אתר" if clean(c) in ("שם האתר", "אתר") else clean(c) for c in grid[h]]
        c_date = next((i for i, c in enumerate(header) if "תאריך" in c and "ריקון" not in c), -1)
        out, cur = [["תאריך"] + [c if i != c_date else "" for i, c in enumerate(header)]], None
        for r in grid[h + 1:]:
            d = parse_date(r[c_date]) if 0 <= c_date < len(r) else None
            if not d and 0 <= c_date < len(r):
                m = re.match(r"\s*(\d{1,2})[/.](\d{1,2})\s*$", r[c_date])   # 27/12 בלי שנה
                d = parse_date(f"{m.group(1)}/{m.group(2)}/{(default or today).year}") if m else None
            cur = d or cur or (default.isoformat() if default else None)
            if cur:
                out.append([(dt.datetime.fromisoformat(cur) - EXCEL_EPOCH).days] + [c if i != c_date else "" for i, c in enumerate(r)])
        try:
            if plan_days(out) and task_col(out) >= 0:
                return out
        except ValueError:
            pass
    return None


def rows_with_day(rows):
    """כל שורה בתכנית עם היום שלה (התאריך כתוב רק בשורה הראשונה של כל יום)."""
    c = next((i for i, h in enumerate(rows[0]) if "תאריך" == clean(h)), 0)
    cur = None
    for r in rows[1:]:
        cur = serial_to_date(r[c] if c < len(r) else None) or cur
        yield cur, r


def plan_days(rows):
    """הימים בתכנית שיש בהם באמת אתר (לא רק תאריך, כותרת או שורת צוות)."""
    c_site = next(i for i, h in enumerate(rows[0]) if clean(h) == "שם אתר")
    site = lambda r: clean(r[c_site]) if c_site < len(r) else ""
    return {d for d, r in rows_with_day(rows) if d and site(r) and site(r) != "שם אתר" and not re.match(r"^צוות\s*\d+", site(r))}


def task_col(rows):
    """העמודה של סוג המשימה. בקובץ של אריאל אין לה כותרת, אז מזהים לפי התוכן."""
    width = max(len(r) for r in rows[:400])
    counts = [sum(1 for r in rows[1:400] if c < len(r) and re.match(r"^(התקנה|החלפה|הזזה|פירוק)", clean(r[c]))) for c in range(width)]
    header = [clean(h) for h in rows[0]]
    notes = next((i for i, h in enumerate(header) if "הערות" in h), -1)
    if notes >= 0:
        counts[notes] = 0
    return max(range(width), key=lambda c: counts[c]) if any(counts) else -1


def merge_plan(base, extra, only_new=False):
    """מכניס לתכנית את הימים שבקובץ החלקי, במקום אותם ימים בתכנית. שאר הימים לא משתנים.
    only_new: תוכנית מגוף המייל רק מוסיפה ימים שאין עדיין באקסל. כשהאקסל המלא מגיע הוא קובע."""
    days = plan_days(extra) - (plan_days(base) if only_new else set())
    if not days:
        return base
    key = lambda h: clean(h).replace(" ", "")
    where = {key(h): i for i, h in reversed(list(enumerate(base[0]))) if key(h)}
    src = {where[key(h)]: i for i, h in enumerate(extra[0]) if key(h) in where}   # לפי שם העמודה: הסדר יכול להיות שונה
    b_task, e_task = task_col(base), task_col(extra)
    if b_task >= 0 and e_task >= 0:
        src[b_task] = e_task
    c_date = where.get("תאריך", 0)
    width = max(len(base[0]), max(src, default=0) + 1)
    new, prev = [], None
    for d, r in rows_with_day(extra):
        if d not in days:
            continue
        row = [r[src[c]] if c in src and src[c] < len(r) else None for c in range(width)]
        if clean(row[where["שםאתר"]]) == "שם אתר":   # שורת כותרת שחוזרת
            continue
        if d != prev:
            row[c_date] = (dt.datetime.fromisoformat(d) - EXCEL_EPOCH).days
            prev = d
        new.append(row)
    kept = [(d, r) for d, r in rows_with_day(base) if d not in days]
    first = min(days)
    before = [r for d, r in kept if not d or d < first]
    after = [r for d, r in kept if d and d >= first]
    return [base[0]] + before + new + after


# ================================================================ Brinks email
COLS = {
    "date": ["תאריך"], "day": ["יום"], "site": ["שם אתר"], "supplier": ["ספק"],
    "device": ["מספר כספת", "מכשיר"], "model": ["דגם"], "ins": ["ביטוח"], "plate": ["פלטת", "פלטה"],
    "task": ["סוג משימה", "משימה"], "serial": ["סריאל"],
}


class TableParser(HTMLParser):
    """אוסף טבלאות HTML כרשימות שורות, עם טיפול ב-rowspan/colspan."""

    def __init__(self):
        super().__init__()
        self.tables, self._stack = [], []

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "table":
            self._stack.append({"rows": [], "row": None, "cell": None})
        elif not self._stack:
            return
        elif tag == "tr":
            self._stack[-1]["row"] = []
        elif tag in ("td", "th") and self._stack[-1]["row"] is not None:
            self._stack[-1]["cell"] = {"text": "", "rs": int(a.get("rowspan") or 1), "cs": int(a.get("colspan") or 1)}
        elif tag == "br" and self._stack[-1]["cell"] is not None:
            self._stack[-1]["cell"]["text"] += " "

    def handle_endtag(self, tag):
        if not self._stack:
            return
        t = self._stack[-1]
        if tag in ("td", "th") and t["cell"] is not None:
            t["row"].append(t["cell"]); t["cell"] = None
        elif tag == "tr" and t["row"] is not None:
            t["rows"].append(t["row"]); t["row"] = None
        elif tag == "table":
            self.tables.append(self._grid(self._stack.pop()["rows"]))

    def handle_data(self, data):
        if self._stack and self._stack[-1]["cell"] is not None:
            self._stack[-1]["cell"]["text"] += data

    @staticmethod
    def _grid(rows):
        grid, carry = [], {}
        for r in rows:
            out, col, cells = [], 0, list(r)
            while cells or col in carry:
                if col in carry:
                    text, left = carry[col]
                    out.append(text)
                    if left > 1: carry[col] = (text, left - 1)
                    else: del carry[col]
                    col += 1
                    continue
                c = cells.pop(0)
                text = re.sub(r"\s+", " ", html.unescape(c["text"])).strip()
                for _ in range(c["cs"]):
                    out.append(text)
                    if c["rs"] > 1: carry[col] = (text, c["rs"] - 1)
                    col += 1
            grid.append(out)
        return grid


def parse_date(s):
    s = str(s or "").strip()
    m = re.match(r"(\d{1,2})[/.](\d{1,2})[/.](\d{2,4})", s)
    if m:
        y = m.group(3); y = "20" + y if len(y) == 2 else y
        return f"{y}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    m = re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else None


def rows_from_html(body: str):
    p = TableParser(); p.feed(body)
    out, seen = [], {}
    for ti, grid in enumerate(p.tables):
        header, last_date = None, None
        for row in grid:
            if any("שם אתר" in c for c in row) and any("סריאל" in c for c in row):
                header = {k: next((i for i, h in enumerate(row) if any(w in h for w in ws)), -1) for k, ws in COLS.items()}
                continue
            if not header:
                continue
            get = lambda k: row[header[k]] if 0 <= header[k] < len(row) else ""
            d = parse_date(get("date")) or (last_date if get("site").strip() and not get("date").strip() else None)
            if not d or not get("site"):
                continue
            last_date = d   # שורה בלי תאריך (תא ריק ולא ממוזג) שייכת ליום של השורה שמעליה
            key = (d, re.sub(r"\D", "", get("device")) or get("site").strip())
            if key in seen and seen[key][1] != ti:  # אותה שורה בטבלה אחרת = המייל המצוטט (הישן) שמתחת לתשובה.
                prev = seen[key][0]  # הגרסה העליונה, החדשה, קובעת. אם חסר בה סריאל ובישנה יש, משלימים ממנה.
                # (שתי שורות באותה טבלה, למשל שני מכשירים לאותו אתר, תמיד נשארות שתיהן)
                if not prev["serial"].strip() and get("serial").strip():
                    prev["serial"] = get("serial")
                continue
            row_out = {"date": d, "day": get("day"), "site": get("site"), "supplier": get("supplier"),
                       "device": get("device"), "model": get("model"),
                       "ins": get("ins").strip().upper() == "V", "plate": get("plate").strip().upper() == "V",
                       "task": get("task"), "serial": get("serial")}
            seen.setdefault(key, (row_out, ti))
            out.append(row_out)
    return out


def fill_serials(rows, older_htmls):
    """סריאל שחסר במייל החדש אבל הופיע במייל קודם של אלי (אותו תאריך ואותה כספת) נכנס לכרטיס."""
    key = lambda r: (r["date"], re.sub(r"\D", "", r.get("device") or "") or (r.get("site") or "").strip())
    old = {}
    for h in older_htmls:
        try:
            for r in rows_from_html(h):
                if (r.get("serial") or "").strip():
                    old.setdefault(key(r), r["serial"])
        except Exception:
            pass
    n = 0
    for r in rows:
        if not (r.get("serial") or "").strip() and key(r) in old:
            r["serial"] = old[key(r)]; n += 1
    if n:
        log(f"  Filled {n} serials from Eli's earlier emails")


def add_other_days(rows, received, older):
    """אם בטבלה החדשה יש רק יום אחד מהשבוע האחרון שלה (למשל רק יום ראשון), הסריאלים של שאר הימים,
    מהשבוע הנוכחי והלאה, נשארים מהמייל הקודם."""
    if not rows:
        return
    last_week = week_of(max(r["date"] for r in rows))
    if len({r["date"] for r in rows if r["date"] >= last_week}) != 1:
        return
    start = week_of(received.date().isoformat())
    for _, item in older:
        try:
            old = rows_from_html(item.HTMLBody or "")
        except Exception:
            continue
        have = {r["date"] for r in rows}
        devs = {dev_no(r["device"]) for r in rows} - {""}
        add = [r for r in old if r["date"] >= start and r["date"] not in have and dev_no(r["device"]) not in devs]
        if old:
            rows.extend(add)
            if add:
                log(f"  The new serials table has one day only, kept {len(add)} rows of the other days from the previous email")
            return   # רק המייל הקודם עם טבלה


def reply_top_text(body):
    """הטקסט שאלי כתב בראש התשובה, לפני ההודעה המצוטטת (From: / מאת:)."""
    t = re.sub(r"(?is)<(style|script)[^>]*>.*?</\1>", " ", body or "")
    t = re.sub(r"(?i)<br\s*/?>|</(p|div|tr|li|h\d)>", "\n", t)
    t = html.unescape(re.sub(r"<[^>]+>", " ", t))
    t = re.sub(r"[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]", "", t)   # סימני כיווניות נסתרים
    t = re.split(r"\n\s*(?:From|מאת|-----Original Message)\s*:?", t, maxsplit=1)[0]
    return re.sub(r"[ \t\u00a0]+", " ", t)


# סריאל בטקסט חופשי: עם אותיות (CDSILS26091706), מספר אחרי "סריאל", או מספר אחרי מילת שינוי ("שונתה18550", "שונה מ 19408 ל 18550")
SERIAL_RE = re.compile(
    r"(?<![A-Z0-9-])(?:[A-Z]{2,}|D\d)[A-Z0-9-]*\d{5,}[A-Z0-9-]*(?![A-Z0-9])"
    r"|סריאל[^\d\n]{0,15}(?<![A-Z])(\d{4,6})(?!\d)"
    r"|(?:שונ(?:ה|תה|ו)|הוחל(?:ף|פה)|עודכ(?:ן|נה)|תוק(?:ן|נה))(?![^\d\n]*מס\S*\s+(?:ה)?(?:כספת|מכשיר))"
    r"[^\d\n]{0,25}(?<![A-Z])(?:\d{5,6}\s*ל\s*-?\s*)?(\d{5,6})(?![\d/]|\s*שטר)")


def text_names_row(text, r):
    """הטקסט של אלי מדבר על השורה הזו: מספר הכספת כתוב בו, או כל המילים של שם האתר."""
    dn = dev_no(r.get("device"))
    if len(dn) >= 4 and dn in re.findall(r"\d{4,}", text):
        return True
    site = _words(r["site"]) - FORM_FILLER
    return len(site) >= 2 and site <= _words(text)


def apply_text_updates(rows, htmls, n_override=1, safe_numbers=()):
    """אלי כותב לפעמים בגוף התשובה בלי טבלה חדשה, למשל "שונה סריאלי ל כלבו גומי אלעד ל CDSILS26091706",
    או שם האתר בשורה אחת ו"שונתה18550" בשורה אחרת. סריאל כזה גובר על הטבלה. המייל החדש ביותר קובע.
    safe_numbers: מספרי הכספות שבאקסל, כדי שמספר כספת לא ייכנס בטעות בתור סריאל."""
    done = set()
    key = lambda r: (r["date"], r.get("device"), r["site"], id(r))
    for n, body in enumerate(htmls):   # מהחדש לישן. טקסט ממייל ישן יותר רק משלים סריאל חסר, לא דורס
        text = reply_top_text(body)
        prev = 0
        for m in SERIAL_RE.finditer(text):
            serial = m.group(1) or m.group(2) or m.group(0)
            if serial in safe_numbers:
                continue
            line_start = max(prev, text.rfind("\n", 0, m.start()) + 1)
            line_end = text.find("\n", m.end())
            line = text[line_start:line_end if line_end >= 0 else len(text)]
            before, after = text[prev:m.end()], text[m.end():m.end() + 40]
            prev = m.end()
            # שם האתר נמצא באותה שורה, אחרת לפני הסריאל, אחרת מיד אחריו
            seg, hits = next(((t, h) for t in (line, before, after)
                              if (h := [r for r in rows if text_names_row(t, r)])), ("", []))
            if len({clean(r["site"]) for r in hits}) != 1:
                if n < n_override and m.group(2):
                    log(f"! Eli wrote about a changed serial {serial}, but the site is not clear. Not updated")
                continue
            hits = [r for r in hits if key(r) not in done]   # מייל חדש יותר כבר קבע את השורה הזו
            if len(hits) > 1:   # כמה מכשירים באותו אתר: רק אם ברור על איזה מהם מדובר
                nums = re.findall(r"\d{4,}", seg)
                hits = [r for r in hits if clean(r.get("serial")) == serial] or \
                       [r for r in hits if dev_no(r.get("device")) in nums] or \
                       [r for r in hits if clean(r.get("serial")) and clean(r["serial"]) in seg] or \
                       [r for r in hits if not clean(r.get("serial"))]
            for r in hits[:1]:
                if n >= n_override and clean(r.get("serial")):
                    continue
                done.add(key(r))
                if clean(r.get("serial")) != serial:
                    log(f"  Serial updated from Eli's text: {r['site']} -> {serial} (was {r.get('serial') or '—'})")
                    r["serial"] = serial


def keep_tasks(email_rows):
    """רק התקנה והחלפה. שורות הזזה/פירוק במייל של ברינקס נזרקות כבר בקריאה."""
    return [e for e in email_rows if norm_task(e.get("task")) in GAPS_TASKS]


IMG_PROMPT = """התמונה היא צילום מסך של מייל מחברת ברינקס עם טבלה (אחת או יותר) של סריאלים לכספות.
עמודות הטבלה (מימין לשמאל): תאריך, יום, שם אתר, ספק, מספר כספת/מכשיר, דגם, ביטוח ברינקס, מגן קיר, בסיס, פלטת יציקה, סוג משימה, סריאלי.
תא התאריך והיום ממוזג לכמה שורות: החל אותו על כל השורות בקבוצה. התעלם משורות הכותרת שחוזרות.
העתק כל שורת נתונים בדיוק כפי שהיא כתובה, כולל טקסט אדום שמצורף לשם האתר. תא ריק = מחרוזת ריקה.
החזר JSON בלבד בצורה:
{"rows":[{"date":"YYYY-MM-DD","day":"ראשון","site":"","supplier":"","device":"","model":"","ins":false,"plate":false,"task":"","serial":""}]}"""


def rows_from_images(images):
    key = os.environ.get("ANTHROPIC_API_KEY")
    if not key:
        log("! The serials email has only an image. To read it set ANTHROPIC_API_KEY,"
            " or use manual upload on the site.")
        return []
    import urllib.request
    content = []
    for p in images:
        ext = p.suffix.lower().lstrip(".")
        mt = {"jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png", "gif": "image/gif"}.get(ext)
        if not mt:
            continue
        content.append({"type": "image", "source": {"type": "base64", "media_type": mt,
                                                     "data": base64.b64encode(p.read_bytes()).decode()}})
    content.append({"type": "text", "text": IMG_PROMPT})
    req = urllib.request.Request(
        "https://api.anthropic.com/v1/messages",
        data=json.dumps({"model": CLAUDE_MODEL, "max_tokens": 8000,
                         "messages": [{"role": "user", "content": content}]}).encode(),
        headers={"x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json"})
    with urllib.request.urlopen(req, timeout=180) as r:
        data = json.loads(r.read())
    text = "".join(b.get("text", "") for b in data.get("content", []) if b.get("type") == "text")
    m = re.search(r"\{.*\}", text, re.S)
    rows = json.loads(m.group(0)).get("rows", []) if m else []
    for r in rows:
        r["date"] = parse_date(r.get("date")) or r.get("date")
    return [r for r in rows if r.get("date")]


# ================================================================ Gaps
DAYS_HE = ["שני", "שלישי", "רביעי", "חמישי", "שישי", "שבת", "ראשון"]  # לפי weekday() של פייתון
TASK_WORDS = ["התקנה", "החלפה", "הזזה", "פירוק"]


def clean(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def dev_no(v):
    return re.sub(r"\D", "", clean(v))


def norm_task(v):
    s = clean(v)
    return next((t for t in TASK_WORDS if t in s), s or "אחר")


def serial_to_date(v):
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return (EXCEL_EPOCH + dt.timedelta(days=int(v))).strftime("%Y-%m-%d")
    return parse_date(v)


def parse_plan(rows):
    """אותו פענוח כמו בדף: שורות תכנית עם תאריך, אתר, מספר כספת וסוג משימה."""
    header = [clean(h) for h in rows[0]]

    def col(*keys):
        for k in keys:
            if k in header:
                return header.index(k)
        for k in keys:
            for i, h in enumerate(header):
                if h and k in h:
                    return i
        return -1

    c_date, c_site, c_dev, c_model = col("תאריך"), col("שם אתר"), col("מספר כספת/מכשיר", "מספר כספת"), col("דגם")
    c_addr, c_region = col("כתובת"), col("מבצע")
    c_task = task_col(rows)
    out, cur = [], None
    for r in rows[1:]:
        g = lambda c: r[c] if 0 <= c < len(r) else None
        if clean(g(c_site)) == "שם אתר":
            continue
        d = serial_to_date(g(c_date))
        if d:
            cur = d
        site = clean(g(c_site))
        if re.match(r"^צוות\s*\d+", site) or not cur or (not site and not dev_no(g(c_dev))):
            continue
        out.append({"date": cur, "site": site, "device": clean(g(c_dev)), "model": clean(g(c_model)), "task": norm_task(g(c_task)),
                    "address": clean(g(c_addr)), "region": clean(g(c_region))})
    return drop_postponed([r for r in out if r["task"] in GAPS_TASKS])   # רק התקנה והחלפה. הזזה, פירוק וכל השאר לא נכנסים בכלל


POSTPONED = re.compile(r"נדח[התו]|הועבר|מיום\s*(ראשון|שני|שלישי|רביעי|חמישי|שישי)|מתאריך")  # נדחה, "החלפה מיום שני"...


CANCELLED = re.compile(r"ביטול")


def moved(p):
    return p.get("moved") or bool(POSTPONED.search(p["site"]))


def drop_postponed(rows):
    """כמו בדף: אותו מספר כספת פעמיים בתוך 21 יום, ואחת השורות "נדחה"/"מיום שני"/"ביטול" - זו משימה אחת, רק השורה האחרונה נחשבת."""
    by = {}
    for i, p in enumerate(rows):
        k = dev_no(p["device"])
        if k:
            by.setdefault(k, []).append((p, i))
    days = lambda a, b: abs((dt.date.fromisoformat(a) - dt.date.fromisoformat(b)).days)
    drop = set()
    for g in by.values():
        if len(g) < 2 or not any(POSTPONED.search(p["site"]) or CANCELLED.search(p["site"]) for p, _ in g):
            continue
        g.sort(key=lambda x: (x[0]["date"], x[1]))
        last = g[-1][0]
        for p, i in g[:-1]:
            if days(last["date"], p["date"]) <= 21:
                drop.add(i)
                last["moved"] = True
    return [p for i, p in enumerate(rows) if i not in drop]


def site_sim(a, b):
    tok = lambda s: [w for w in re.sub(r"[^\w\s]", " ", re.split(r"-לקוח|–|\(", clean(s))[0]).split() if len(w) > 1]
    A, B = tok(a), set(tok(b))
    return sum(1 for w in A if w in B) / min(len(A), len(B)) if A and B else 0


def match_pairs(plan_rows, email_rows):
    """מתאים כל שורה ממייל ברינקס לשורה בתכנית (לפי מספר כספת, ואם אין - לפי שם האתר).
    מחזיר (plan, email, pairs) כש-pairs היא רשימת (אינדקס בתכנית או -1, שורת מייל)."""
    plan = parse_plan(plan_rows)
    plan, email_rows = apply_overrides(plan, [dict(e) for e in email_rows], load_overrides())
    days_apart = lambda a, b: abs((dt.date.fromisoformat(a) - dt.date.fromisoformat(b)).days)
    used, pairs = set(), []
    for e in email_rows:
        dn, pi = dev_no(e.get("device")), -1
        if dn:
            cands = [i for i, p in enumerate(plan) if i not in used and dev_no(p["device"]) == dn
                     and days_apart(p["date"], e["date"]) <= (21 if moved(p) else 7)]
            cands.sort(key=lambda i: days_apart(plan[i]["date"], e["date"]))
            pi = cands[0] if cands else -1
        if pi < 0:
            best = 0.6
            for i, p in enumerate(plan):
                if i in used or days_apart(p["date"], e["date"]) > 7:
                    continue
                s = site_sim(p["site"], e.get("site", "")) + (0.01 if p["date"] == e["date"] else 0)
                if s >= best:
                    best, pi = s, i
        if pi >= 0:
            used.add(pi)
        pairs.append((pi, e))
    return plan, pairs


TEMP_DAYS = set()   # ימים שנלקחו מהמייל המוקדם של אריאל: לוז זמני להתארגנות, עד שהאקסל המלא מגיע


def missing_in_email(p, email_rows):
    """משימה שאמורה להיות במייל הסריאלים (הוא כבר כולל את השבוע שלה) ולא נמצאה בו. לא ביום זמני.
    אם יש בו רק יום אחד מהשבוע, הוא חלקי, ולכן רק היום הזה נבדק."""
    if p["date"] in TEMP_DAYS:
        return False
    days = {e["date"] for e in email_rows if e.get("date") and week_of(e["date"]) == week_of(p["date"])}
    return p["date"] in days if len(days) == 1 else bool(days)


def find_gaps(plan_rows, email_rows):
    """פערים רק במספר כספת (כששני המספרים קיימים ושונים) וביום. האקסל קובע."""
    plan, pairs = match_pairs(plan_rows, email_rows)
    gaps = []
    for pi, e in pairs:
        if pi < 0:
            continue
        p = plan[pi]
        dn = dev_no(e.get("device"))
        if p["task"] not in GAPS_TASKS:
            continue
        dev_diff = bool(dn and dev_no(p["device"]) and dev_no(p["device"]) != dn)
        day_diff = p["date"] != e["date"] and not moved(p)
        no_dev = bool(not dn and dev_no(p["device"]))   # חסר בטבלת הסריאלים: מושלם מהאקסל, אבל מדווח
        no_dev_both = not dn and not dev_no(p["device"])   # אין מספר כספת בשום מקום: פער
        if p["date"] in TEMP_DAYS:   # לוז זמני: שום דבר לא נחשב פער עד שהאקסל המלא מגיע
            continue
        if dev_diff or day_diff or no_dev or no_dev_both:
            gaps.append({"plan": p, "email": e, "dev": dev_diff, "day": day_diff, "nodev": no_dev, "nodev_both": no_dev_both})
    # באקסל ולא במייל הסריאלים (באותו שבוע): ברינקס צריכים לאשר
    matched = {pi for pi, _ in pairs if pi >= 0}
    for i, p in enumerate(plan):
        if i not in matched and p["task"] in GAPS_TASKS and missing_in_email(p, email_rows):
            gaps.append({"plan": p, "email": {}, "dev": False, "day": False, "missing": True})
    return gaps


def day_label(d):
    x = dt.date.fromisoformat(d)
    return f"{DAYS_HE[x.weekday()]} {x.day}/{x.month}"


def gaps_email_html(gaps):
    td = 'style="border:1px solid #bbb;padding:4px 8px"'
    rows = ""
    for g in gaps:
        p, e = g["plan"], g["email"]
        what = []
        if g["dev"]:
            what.append(f"מספר כספת: אצלכם {html.escape(clean(e.get('device')))}, בתכנית {html.escape(p['device'])}")
        if g["day"]:
            what.append(f"יום: אצלכם {day_label(e['date'])}, בתכנית {day_label(p['date'])}")
        if g.get("nodev"):
            what.append(f"מספר כספת חסר בטבלת הסריאלים. לפי התכנית: {html.escape(p['device'])}")
        if g.get("nodev_both"):
            what.append("חסר מספר כספת: לא מופיע בתכנית וגם לא בטבלת הסריאלים")
        if g.get("missing"):
            what.append("חוסר התאמה: המשימה בתכנית, אבל לא מופיעה בטבלת הסריאלים של אלי")
        rows += (f"<tr><td {td}>{html.escape(p['site'])}</td><td {td}>{html.escape(p['task'])}</td>"
                 f"<td {td}>{day_label(p['date'])}</td><td {td}>{html.escape(p['device'] or '—')}</td>"
                 f"<td {td}>{html.escape(clean(e.get('serial')))}</td><td {td}>{'<br>'.join(what)}</td></tr>")
    return (f'<div dir="rtl" style="font-family:Arial,sans-serif;font-size:11pt">'
            f"<p>אריאל, לאוניד שלום,</p><p>מצאתי חוסר התאמה בין טבלת הסריאלים של אלי לבין תכנית ההתקנות. "
            f"הנתונים הנכונים הם לפי התכנית:</p>"
            f'<table style="border-collapse:collapse" dir="rtl"><tr>'
            f"<th {td}>אתר</th><th {td}>משימה</th><th {td}>יום לפי התכנית</th><th {td}>מספר כספת לפי התכנית</th>"
            f"<th {td}>סריאל</th><th {td}>הפער</th></tr>{rows}</table>"
            f"<p>אשמח שתבדקו ותעדכנו.</p><p>תודה,</p></div>")


def open_gaps_draft(gaps):
    """פותח ב-Outlook טיוטה לאישור. לא שולח."""
    mail = outlook_app().CreateItem(0)
    mail.To = GAPS_EMAIL_TO
    mail.Subject = f"פערים בסריאלים לכספות ({len(gaps)})"
    if mail_backend() == "imap":   # בלינוקס אין חלון של Outlook: הטיוטה נשמרת בתיקיית הטיוטות
        mail.HTMLBody = gaps_email_html(gaps)
        mail.Save()
        log(f"✉ Draft saved in your Drafts folder, to {GAPS_EMAIL_TO}. Open Outlook (phone or web), check it and press Send only if you approve.")
        return
    mail.Display()                       # מציג את החלון קודם, כדי שהחתימה שלך תיכנס
    mail.HTMLBody = gaps_email_html(gaps) + mail.HTMLBody
    log(f"✉ Draft opened to {GAPS_EMAIL_TO}. Check it and press Send in Outlook only if you approve.")


# ================================================================ Brinks replies
GAPS_SUBJECT = "פערים בסריאלים לכספות"
REPLY_PROMPT = """אתה עוזר לרכז לוז התקנות כספות. שלחנו לחברת ברינקס מייל עם פערים בין תכנית ההתקנות שלנו לבין טבלת הסריאלים שלהם.
להלן הפערים הפתוחים (JSON):
{gaps}

להלן התשובה שהתקבלה מברינקס (טקסט חופשי, בלי הציטוט של המייל המקורי):
---
{reply}
---

חלץ מהתשובה רק שינויים מפורשים שהם מבקשים או מאשרים, לכל כספת:
- field "date": יום/תאריך אחר להתקנה (value בפורמט YYYY-MM-DD; השבוע הרלוונטי מופיע בפערים).
- field "device": מספר כספת אחר (value = המספר).
- field "serial": סריאל אחר או חדש (value = הסריאל).
- field "confirm_plan": הם מאשרים שהתכנית שלנו נכונה ויתקנו אצלם (value ריק).
device_in_plan = מספר הכספת כפי שמופיע בתכנית שלנו לאותו אתר (מתוך הפערים).
אל תמציא שינויים. אם אין שינוי ברור, החזר רשימה ריקה.
החזר JSON בלבד: {{"changes":[{{"device_in_plan":"","site":"","field":"","value":"","quote":""}}],"summary":""}}"""


def claude_json(content, max_tokens=4000):
    key = os.environ.get("ANTHROPIC_API_KEY")
    if not key:
        return None
    import urllib.request
    req = urllib.request.Request(
        "https://api.anthropic.com/v1/messages",
        data=json.dumps({"model": CLAUDE_MODEL, "max_tokens": max_tokens,
                         "messages": [{"role": "user", "content": content}]}).encode(),
        headers={"x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json"})
    with urllib.request.urlopen(req, timeout=180) as r:
        data = json.loads(r.read())
    text = "".join(b.get("text", "") for b in data.get("content", []) if b.get("type") == "text")
    m = re.search(r"\{.*\}", text, re.S)
    return json.loads(m.group(0)) if m else None


def overrides_file():
    return OUTPUT_DIR / "approved_changes.json"


def load_overrides():
    try:
        return json.loads(overrides_file().read_text(encoding="utf-8"))
    except Exception:
        return []


def save_overrides(items):
    overrides_file().write_text(json.dumps(items, ensure_ascii=False, indent=1), encoding="utf-8")


def apply_overrides(plan, email_rows, overrides):
    """שינויים שאישרת: יום/מספר כספת משנים את שורת התכנית, סריאל משנה את שורת המייל."""
    for o in overrides:
        k = dev_no(o.get("device_in_plan"))
        if not k:
            continue
        for p in plan:
            if dev_no(p["device"]) == k:
                if o["field"] == "date" and parse_date(o.get("value")):
                    p["date"] = parse_date(o["value"])
                elif o["field"] == "device" and dev_no(o.get("value")):
                    p["device"] = clean(o["value"])
                p["override"] = True
        target = dev_no(o.get("value")) if o["field"] == "device" else k
        for e in email_rows:
            if o["field"] == "serial" and dev_no(e.get("device")) in (k, target):
                e["serial"] = clean(o.get("value"))
    return plan, email_rows


def reply_text_only(body):
    """מחזיר רק את הטקסט החדש בתשובה, בלי הציטוט של המייל הקודם."""
    cut = re.split(r"\n\s*(?:From:|מאת:|-----Original Message-----|________________________________|On .+ wrote:)", body or "", maxsplit=1)[0]
    return cut.strip()


def fetch_replies(used_ids, seen_ids=()):
    """תשובות מברינקס למייל הפערים שעוד לא נלקח מהן מספר. "seen": כבר נבדקה בריצה קודמת ולא נמצא בה כלום."""
    ns = outlook_app().GetNamespace("MAPI")
    since = dt.datetime.now() - dt.timedelta(days=DAYS_BACK)
    out = []
    for folder in iter_folders(ns.GetDefaultFolder(6)):
        try:
            items = folder.Items.Restrict("[ReceivedTime] >= '" + since.strftime("%m/%d/%Y %H:%M %p") + "'")
        except Exception:
            continue
        for item in items:
            subj = item.Subject or ""
            if getattr(item, "Class", None) != 43 or GAPS_SUBJECT not in subj or not REPLY_PREFIX.match(subj):
                continue   # רק תשובות (RE: / השב:), לא המייל שאתה שלחת
            sender = f"{getattr(item, 'SenderName', '')} {getattr(item, 'SenderEmailAddress', '')}".lower()
            if not any(k.lower() in sender for k in BRINKS_SENDER_KEYWORDS):
                continue
            if item.EntryID in used_ids:
                continue
            rt = item.ReceivedTime
            body = item.Body or ""
            out.append({"id": item.EntryID, "from": item.SenderName, "received": f"{rt.day:02d}/{rt.month:02d} {rt.hour:02d}:{rt.minute:02d}",
                        "text": reply_text_only(body), "full": body, "seen": item.EntryID in seen_ids})
    return out


def review_replies(replies, gaps):
    """מציג לך כל שינוי שברינקס ביקשו, ושומר רק את מה שאישרת."""
    state_path = OUTPUT_DIR / ".replies_seen.json"
    approved = load_overrides()
    gaps_ctx = [{"site": g["plan"]["site"], "device_in_plan": g["plan"]["device"], "date_in_plan": g["plan"]["date"],
                 "device_in_brinks": clean(g["email"].get("device")), "date_in_brinks": g["email"].get("date", "")} for g in gaps]
    changed = False
    for r in replies:
        log(f"\n✉ Reply from {r['from']} ({r['received']}):\n{r['text'][:1200]}\n")
        res = claude_json([{"type": "text", "text": REPLY_PROMPT.format(gaps=json.dumps(gaps_ctx, ensure_ascii=False), reply=r["text"][:6000])}])
        if res is None:
            log("  (No ANTHROPIC_API_KEY, so the reply is not analyzed. If something must change, update the Excel.)")
            continue
        changes = [c for c in res.get("changes", []) if c.get("field") in ("date", "device", "serial", "confirm_plan")]
        if not changes:
            log("  No explicit change in the reply. " + clean(res.get("summary")))
        for c in changes:
            if c["field"] == "confirm_plan":
                log(f"  ✓ {c.get('site')}: Brinks confirm the plan is correct.")
                continue
            what = {"date": "day", "device": "safe number", "serial": "serial"}[c["field"]]
            val = day_label(parse_date(c["value"])) if c["field"] == "date" and parse_date(c.get("value")) else c.get("value")
            ans = input(con(f"  ? {c.get('site')} (safe {c.get('device_in_plan')}): change {what} to {val}? "
                        f"[\"{clean(c.get('quote'))[:80]}\"] (y/n): ")).strip()
            if ans in ("כ", "כן", "y", "yes", "Y"):
                c.update({"approved_at": f"{dt.datetime.now():%d/%m/%Y %H:%M}", "reply_from": r["from"]})
                approved.append(c)
                changed = True
                log("    ✓ Saved. The schedule will follow it.")
            else:
                log("    ✗ Not changed. The Excel stays the source of truth.")
    try:
        seen = json.loads(state_path.read_text(encoding="utf-8"))
    except Exception:
        seen = []
    state_path.write_text(json.dumps(seen + [r["id"] for r in replies]), encoding="utf-8")
    if changed:
        save_overrides(approved)
    return changed


def seen_reply_ids():
    try:
        return set(json.loads((OUTPUT_DIR / ".replies_seen.json").read_text(encoding="utf-8")))
    except Exception:
        return set()


# ================================================================ Brinks replies without an API key (v1.59)
# Ariel / Leonid answer the gaps email with the missing safe numbers (Leonid, 17/12: a small table "20850001001 / 20850001002").
# The server finds the numbers, matches them to the gaps "no safe number in Excel or in Eli's table",
# and fills them in AUTOMATICALLY (איגור, 17/12: "זה תשובה לפערים"). They are also published as replies:pending,
# where IGOR sees what was taken and can swap two numbers of the same site or undo.
SAFE_NO_RE = re.compile(r"(?<![A-Za-z\d])(?<!\d[/.:-])(\d{11}|\d{5})(?![A-Za-z\d])(?![/.:-]\d)")   # מספרי כספת: 5 או 11 ספרות. לא חלק מטלפון או תאריך
REPLIES_KEY = "replies:pending"
REPLY_PREFIX = re.compile(r"^\s*(?:(?:RE|השב|תשובה)\s*:\s*)+", re.I)


def viewer_rpc(name, params):
    cfg = json.loads(VIEWER_CONFIG.read_text(encoding="utf-8"))
    import urllib.request
    req = urllib.request.Request(cfg["supabase_url"].rstrip("/") + "/rest/v1/rpc/" + name,
                                 data=json.dumps({"p_token": cfg["admin_token"], **params}, ensure_ascii=False).encode(),
                                 headers={"apikey": cfg["key"], "Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=20) as r:
        t = r.read()
    return json.loads(t) if t else None


def used_reply_ids():
    """תשובות שכבר נלקחו מהן מספרים, וגם "undo:<מספר>" למספר שביטלת באפליקציה. לא נקלטים שוב."""
    try:
        return set(json.loads((OUTPUT_DIR / ".replies_used.json").read_text(encoding="utf-8")))
    except Exception:
        return set()


def add_used_replies(ids):
    (OUTPUT_DIR / ".replies_used.json").write_text(json.dumps(sorted(used_reply_ids() | set(ids))), encoding="utf-8")


def plain_line(s):
    return clean(re.sub(r"[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]", "", s or ""))


def proposals_from_reply(r, gaps, used):
    """מספרי כספת מתשובה -> זוגות (הצעה, פער) לשורות שחסר בהן מספר כספת גם באקסל וגם בטבלה של אלי.
    שורה שכתוב בה הסריאל או שם האתר -> לאותה כספת. השאר לפי הסדר שבו הופיעו במייל הפערים, רק אם הכמות זהה.
    הסריאל יכול להיות חסר (אלי עוד לא שלח אותו): אז המספר נשמר לפי האתר והיום."""
    left = [g for g in gaps if g.get("nodev_both")]
    if not left:
        return []
    nums = []
    for line in (r["text"] or "").splitlines():
        for m in SAFE_NO_RE.finditer(line):
            if re.search(r"סריאל\S*[\s:-]*$", line[:m.start()]):
                continue
            if m.group(1) not in used and m.group(1) not in [n for n, _ in nums]:
                nums.append((m.group(1), line))
    pairs, rest = [], []
    for n, line in nums:
        exact = [g for g in left if clean(g["email"].get("serial")) and clean(g["email"]["serial"]) in line]
        by_site = [g for g in left if site_sim(g["plan"]["site"], line) >= 0.6]
        g = exact[0] if exact else by_site[0] if by_site and len({clean(x["plan"]["site"]) for x in by_site}) == 1 else None
        if g:
            left.remove(g)
            pairs.append((n, g))
        else:
            rest.append(n)
    # בלי שם אתר ליד המספר: רק פערים שמופיעים במייל שעליו ענו (הציטוט). בלי ציטוט, רק בתשובה חדשה.
    quote = plain_line((r.get("full") or "")[len(r["text"] or ""):])
    quoted = [g for g in left if plain_line(g["plan"]["site"]) in quote]
    left = quoted if quoted or r.get("seen") else left
    if rest and len(rest) == len(left):
        pairs += list(zip(rest, left))
    out = []
    for n, g in pairs:
        p, e = g["plan"], g["email"]
        serial = clean(e.get("serial"))
        o = {"id": hashlib.sha1(f"{r['id']}|{serial or e['site']}|{n}".encode()).hexdigest()[:12], "serial": serial or "—",
             "site": p["site"], "date": p["date"], "task": p["task"], "value": n,
             "from": r["from"], "received": r["received"], "status": "auto"}
        if not serial:   # אין סריאל לזהות לפיו: האתר והיום כפי שהם בטבלה של אלי
            o.update({"row_site": clean(e["site"]), "row_date": e["date"]})
        out.append((o, g))
    return out


def same_reply_row(o, i):
    """אותה כספת: לפי הסריאל, ואם לא היה סריאל כשהתשובה הגיעה, לפי האתר והמספר."""
    if o.get("field") not in ("device_by_serial", "device_by_site"):
        return False
    if i.get("row_site"):
        return o["field"] == "device_by_site" and o.get("id") == i["id"]
    return o["field"] == "device_by_serial" and o.get("serial") == i["serial"]


def reply_override(i, at):
    o = {"field": "device_by_site" if i.get("row_site") else "device_by_serial", "serial": i["serial"], "value": i["value"],
         "site": i.get("site"), "date": i.get("date"), "reply_from": i.get("from"), "approved_at": at}
    if i.get("row_site"):
        o.update({"id": i["id"], "row_site": i["row_site"], "row_date": i["row_date"]})
    return o


def apply_reply_devices(email_rows):
    """מספרי כספת מתשובה של ברינקס: נכנסים לשורה של אותו סריאל (או אותו אתר, אם לא היה סריאל), רק אם אין שם מספר כספת."""
    n = 0
    for o in load_overrides():
        if o.get("field") == "device_by_serial":
            hits = [e for e in email_rows if clean(e.get("serial")) == o.get("serial") and not dev_no(e.get("device"))]
        elif o.get("field") == "device_by_site":
            near = lambda e: abs((dt.date.fromisoformat(e["date"]) - dt.date.fromisoformat(o["row_date"])).days)
            rows = [e for e in email_rows if clean(e.get("site")) == o["row_site"] and near(e) <= 21]
            if any(dev_no(e.get("device")) == o["value"] for e in rows):
                continue   # כבר שם
            hits = sorted((e for e in rows if not dev_no(e.get("device"))), key=near)[:1]
        else:
            continue
        for e in hits:
            e["device"] = o["value"]
            e["device_from_reply"] = True   # כך האפליקציה יודעת שמותר לה להחליף/לבטל אותו
            n += 1
    if n:
        log(f"  Filled {n} safe numbers from Brinks replies")


def consume_reply_decisions(email_rows):
    """מה שעשית באפליקציה (replies:pending): החלפה בין שני מספרים, ביטול, או "הבנתי" שמסתיר את ההודעה."""
    try:
        cur = viewer_rpc("lz_flag_get", {"p_key": REPLIES_KEY}) or {}
    except Exception as ex:
        log(f"  (Reading reply approvals from the site failed: {ex})")
        return
    items = cur.get("items") or []
    if not items:
        return
    approved, done = load_overrides(), False
    have_dev = {clean(e.get("serial")) for e in email_rows if dev_no(e.get("device"))}
    old = (dt.date.today() - dt.timedelta(days=14)).isoformat()
    keep = []
    for i in items:
        if i.get("status") == "auto" and (i.get("date") or "9") >= old:   # נקלט אוטומטית. אם החלפת באפליקציה, המספר מתעדכן
            cur_o = next((o for o in approved if same_reply_row(o, i)), None)
            if cur_o and cur_o.get("value") != i["value"]:
                log(f"  ⇄ Changed in the app: {i.get('site')} serial {i['serial']} -> safe {i['value']}")
                cur_o["value"] = i["value"]
                done = True
            keep.append(i)
        elif i.get("status") == "undo":
            approved = [o for o in approved if not same_reply_row(o, i)]
            log(f"  ↶ Undone in the app: {i.get('site')} serial {i['serial']} (safe {i['value']} removed)")
            add_used_replies([f"undo:{i['value']}"])
            done = True
        elif i.get("status") in ("seen", "auto"):
            done = True
        elif i.get("status") == "ok":
            approved = [o for o in approved if not same_reply_row(o, i)]
            approved.append(reply_override(i, i.get("at") or f"{dt.datetime.now():%d/%m/%Y %H:%M}"))
            log(f"  ✓ Approved in the app: {i.get('site')} serial {i['serial']} -> safe {i['value']}")
            done = True
        elif i.get("status") == "no":
            log(f"  ✗ Rejected in the app: {i.get('site')} serial {i['serial']} -> safe {i['value']}")
            done = True
        elif i.get("serial") in have_dev or (i.get("date") or "9") < old:
            done = True   # אלי כבר שלח מספר כספת, או שהמשימה עברה מזמן
        else:
            keep.append(i)
    if done:
        save_overrides(approved)
        try:
            viewer_rpc("lz_flag_set", {"p_key": REPLIES_KEY, "p_value": {"items": keep, "updated": f"{dt.datetime.now():%d/%m/%Y %H:%M}"}})
        except Exception as ex:
            log(f"  (Updating reply approvals on the site failed: {ex})")


def handle_replies(plan_rows, email_rows, auto):
    """תשובות למייל הפערים (מאריאל, לאוניד או כל כתובת של ברינקס). תשובה שלא נלקח ממנה מספר נבדקת שוב
    בכל ריצה כל עוד חסר מספר כספת, כדי שלא תאבד רק כי בפעם הראשונה לא הובנה."""
    used_ids = used_reply_ids()
    gaps = find_gaps(plan_rows, email_rows)
    open_gaps = [g for g in gaps if g.get("nodev_both")]
    replies = [r for r in fetch_replies(used_ids, seen_reply_ids()) if open_gaps or not r["seen"]]
    if not replies:
        return
    log(f"✉ Checking {len(replies)} Brinks replies to the gaps email ({sum(not r['seen'] for r in replies)} new)")
    plan = parse_plan(plan_rows)
    used = {dev_no(x.get("device")) for x in plan + email_rows if dev_no(x.get("device"))}
    used |= {clean(e.get("serial")) for e in email_rows} | {u[5:] for u in used_ids if u.startswith("undo:")}
    try:
        pend = (viewer_rpc("lz_flag_get", {"p_key": REPLIES_KEY}) or {}).get("items") or []
    except Exception:
        pend = None
    taken = {i["serial"] for i in pend or [] if i.get("status") in ("pending", "auto")}
    new, other, seen, consumed = [], [], [], []
    for r in replies:
        if not r["seen"]:
            log(f"\n✉ Reply from {r['from']} ({r['received']}):\n{r['text'][:600]}\n")
        pairs = [(p, g) for p, g in proposals_from_reply(r, open_gaps, used) if p.get("row_site") or p["serial"] not in taken]
        props = [p for p, _ in pairs]
        for p, g in pairs:
            open_gaps = [x for x in open_gaps if x is not g]   # תשובה נוספת לא תמלא את אותה שורה שוב
            taken.add(p["serial"])
            used.add(p["value"])
            log(f"  → {p['site']} ({p['date'][8:]}/{p['date'][5:7]}), serial {p['serial']}: safe {p['value']} (filled in)")
        if props:
            new += props
            consumed.append(r["id"])
        elif r["seen"]:
            continue
        else:
            other.append(r)
            continue
        seen.append(r["id"])
    if new:
        approved = load_overrides()
        for p in new:
            approved = [o for o in approved if not same_reply_row(o, p)]
            approved.append(reply_override(p, f"auto {dt.datetime.now():%d/%m/%Y %H:%M}"))
        save_overrides(approved)
        add_used_replies(consumed)
        try:
            if pend is None:
                raise RuntimeError("could not read replies:pending")
            viewer_rpc("lz_flag_set", {"p_key": REPLIES_KEY, "p_value": {"items": pend + new, "updated": f"{dt.datetime.now():%d/%m/%Y %H:%M}"}})
            notify("לוז התקנות: ברינקס ענו", f"{len(new)} מספרי כספת נקלטו מהתשובה. אפשר לבדוק ולהחליף באפליקציה")
        except Exception as ex:
            log(f"! Publishing the reply to the app failed (the numbers are in the schedule anyway): {ex}")
    for r in other:
        if not auto and os.environ.get("ANTHROPIC_API_KEY"):
            review_replies([r], gaps)   # שומר בעצמו שהתשובה נקראה
            continue
        notify(f"לוז התקנות: {r['from']} ענה למייל הפערים", "לא זיהיתי בתשובה מספרי כספת למשימות החסרות. כדאי לקרוא אותה במייל.")
        seen.append(r["id"])
    if seen:
        path = OUTPUT_DIR / ".replies_seen.json"
        path.write_text(json.dumps(sorted(seen_reply_ids() | set(seen))), encoding="utf-8")


# ================================================================ Reset requests (v1.66)
# אריאל שולח "תעלה בבקשה איפוס לכספות האלו", ולכל כספת צילום של שורה ממערכת הניטור.
# כל כספת נכנסת ללוז כמשימת "איפוס" ביום שבו נשלח המייל (המפתח resets:list באתר). "בוצע" מסומן באפליקציה (resets:done).
# המספרים נקראים מהתמונה עם Tesseract, בחינם ועל השרת עצמו. מה שלא נקרא בוודאות מופיע עם התמונה, בלי ניחוש.
RESETS_KEY = "resets:list"
RESET_KEEP_DAYS = 60
RESET_DONE_TO = "Ariel.Zakuta@brinksinc.com"   # לכאן נשלח "האיפוס בוצע", אחרי ש-IGOR לחץ "בוצע" באפליקציה
RESET_MAILS = []   # (received, item) מאריאל, מתמלא ב-fetch_from_outlook
RESET_RE = re.compile(r"(?<![\u0590-\u05FF])[בהול]?(?:איפוס|איפוסים|לאפס|תאפס|תאפסו|אפס)(?![\u0590-\u05FF])|\breset\b", re.I)
OCR_DIR = HERE / "ocr"
_PYPI = "https://files.pythonhosted.org/packages/"
_TESS = "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/4.1.0/"
OCR_FILES = [   # גרסאות קבועות עם חתימה: קובץ שונה לא ייטען. Python 3.12 על Linux 64 ביט (Mint 22 / Ubuntu 24.04)
    (_PYPI + "81/1f/b856cc14973005ed41680bc1a9709a6c2ce5bff8eb9cead7bf3b365154f8/tesserocr-2.13.0-cp312-cp312-manylinux_2_27_x86_64.manylinux_2_28_x86_64.whl",
     "a3e260356d153c080b1af169ea5858a3abfe71c86765b0aea32251295183dceb"),
    (_PYPI + "e6/99/fdf65cc539e266ab93546c261bdf98411fe165c6e4e13f9dbf597097192b/pillow-13.0.0-cp312-cp312-manylinux_2_27_x86_64.manylinux_2_28_x86_64.whl",
     "42d63be3af4f9b951b199b0a9d23365d37ab14687e6d77b74940432c8515c4ca"),
    (_TESS + "eng.traineddata", "7d4322bd2a7749724879683fc3912cb542f19906c83bcc1a52132556427170b2"),
    (_TESS + "heb.traineddata", "11f9e43ab227f786352a50f75c94c2e9906f1baba86d93276da19da7ce0904db"),
]


def ocr_engine():
    """(tesserocr, PIL.Image), או None אם אי אפשר לקרוא תמונות במחשב הזה.
    בפעם הראשונה מוריד את הקורא (כ-18MB) לתיקייה ocr ליד הסקריפט. בלי sudo ובלי להתקין כלום במערכת."""
    import platform
    if not (sys.platform == "linux" and platform.machine() == "x86_64" and sys.version_info[:2] == (3, 12)):
        return None
    try:
        if not (OCR_DIR / "ready").exists():
            import io
            import shutil
            import urllib.request
            import zipfile
            log("  Downloading the picture reader (one time)")
            tmp = OCR_DIR.with_name("ocr.new")
            shutil.rmtree(tmp, ignore_errors=True)
            tmp.mkdir()
            for url, sha in OCR_FILES:
                with urllib.request.urlopen(url, timeout=60) as r:
                    data = r.read()
                if hashlib.sha256(data).hexdigest() != sha:
                    raise RuntimeError(f"checksum mismatch: {url.rsplit('/', 1)[-1]}")
                if url.endswith(".whl"):
                    zipfile.ZipFile(io.BytesIO(data)).extractall(tmp)
                else:
                    (tmp / url.rsplit("/", 1)[-1]).write_bytes(data)
            (tmp / "ready").write_text("ok")
            shutil.rmtree(OCR_DIR, ignore_errors=True)
            tmp.rename(OCR_DIR)
        if str(OCR_DIR) not in sys.path:
            sys.path.insert(0, str(OCR_DIR))
        import tesserocr
        from PIL import Image
        return tesserocr, Image
    except Exception as ex:
        log(f"  (The picture reader is not available: {ex})")
        return None


def read_safes_picture(path, engine):
    """מספרי הכספות בצילום של מערכת הניטור: העמודה השמאלית ("מספר כספת").
    מחזיר (רשימת {device, name}, האם זה נראה כמו צילום של המערכת). מספר נכנס רק אם שתי קריאות בגדלים שונים מסכימות עליו."""
    T, Image = engine
    im = Image.open(path).convert("L")
    if im.width < 200 or im.height < 25:
        return [], False
    reads, looks = [], False
    for k in (2, 3):
        with T.PyTessBaseAPI(path=str(OCR_DIR), lang="eng", psm=11) as api:   # 11 = טקסט מפוזר. מצב "בלוק" מבלבל כאן 5 ו-9
            api.SetImage(im.resize((im.width * k, im.height * k), Image.LANCZOS))
            api.Recognize()
            words = []
            for w in T.iterate_level(api.GetIterator(), T.RIL.WORD):
                try:
                    words.append(((w.GetUTF8Text(T.RIL.WORD) or "").strip(), [v // k for v in w.BoundingBox(T.RIL.WORD)]))
                except Exception:
                    continue
        looks = looks or any(t == "XML" or re.fullmatch(r"\d\d/\d\d/\d{4}", t) for t, _ in words)
        reads.append([(t, b) for t, b in words if re.fullmatch(r"\d{5}|\d{11}", t) and (b[0] + b[2]) / 2 < im.width * 0.2])
    out = []
    for t, b in reads[1]:
        if not any(t == t2 and abs(b[1] - b2[1]) < 8 for t2, b2 in reads[0]):
            continue
        name = ""
        try:
            mid, half = (b[1] + b[3]) // 2, max(12, b[3] - b[1] + 3)
            cell = im.crop((b[2] + int(im.width * .012), max(0, mid - half), b[2] + int(im.width * .105), min(im.height, mid + half)))
            with T.PyTessBaseAPI(path=str(OCR_DIR), lang="heb", psm=7) as api:
                api.SetImage(cell.resize((cell.width * 3, cell.height * 3), Image.LANCZOS))
                name = tidy_name(api.GetUTF8Text())
        except Exception:
            pass
        out.append({"device": t, "name": name})
    return out, looks


def tidy_name(t):
    """"...וס מאפייה תל אביב SC" -> "מאפייה תל אביב": בלי המילה שנחתכה ליד שלוש הנקודות ובלי אותיות לועזיות ומספרים."""
    t = clean(re.sub(r"[\u200e\u200f]", "", t or ""))
    t = re.sub(r"^(?:\.{2,}|…)[\u0590-\u05FF]+\s", "", t)
    return clean(" ".join(w for w in t.split() if len(re.findall(r"[\u0590-\u05FF]", w)) > 1))


def attachment_cid(a):
    cid = getattr(a, "ContentId", None)
    if cid is None:
        try:   # Outlook ב-Windows
            cid = a.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F")
        except Exception:
            cid = ""
    return (cid or "").lower()


def reset_request(received, item, workdir, engine):
    """בקשת איפוס מתוך מייל אחד: רשימת {device, name, path}. None = המייל הוא לא בקשת איפוס."""
    body, subject = item.HTMLBody or "", item.Subject or ""
    reply = bool(REPLY_PREFIX.match(subject))
    top = re.split(r"(?i)>\s*(?:From|מאת)\s*:", body, maxsplit=1)[0] if reply else body   # בתשובה: רק מה שמעל המייל המצוטט
    no_tables = re.sub(r"(?is)<table[^>]*>.*?</table>", " ", top)
    text = re.split(r"\n\s*בברכה", reply_top_text(no_tables), maxsplit=1)[0]
    if not (RESET_RE.search(text) or (not reply and RESET_RE.search(subject))):
        return None
    if rows_from_html(body) or plan_from_body(body, subject, received):   # לוז או סריאלים שיש בהם הערת איפוס
        return None
    out, have = [], set()

    def add(device, name="", path=None):
        if device and device in have:
            return
        have.add(device)
        out.append({"device": device, "name": name, "path": path})
    p = TableParser(); p.feed(top)
    for grid in p.tables:   # טבלה אמיתית (לא תמונה) עם עמודת "מספר כספת"
        for h, row in enumerate(grid):
            c = next((i for i, x in enumerate(row) if "מספר כספת" in clean(x)), -1)
            if c < 0:
                continue
            n = next((i for i, x in enumerate(row) if clean(x) in ("שם כספת", "שם אתר")), -1)
            for r in grid[h + 1:]:
                if c < len(r) and re.fullmatch(r"\d{5}|\d{11}", clean(r[c])):
                    add(clean(r[c]), clean(r[n]) if 0 <= n < len(r) else "")
            break
    for m in SAFE_NO_RE.finditer(text):
        add(m.group(1))
    cids = {c.lower() for c in re.findall(r"(?i)cid:([^\"'\s>]+)", top)}
    pics = []
    atts = getattr(item, "InlineImages", None) or item.Attachments
    for i in range(atts.Count):
        a = atts.Item(i + 1)
        if not (a.FileName or "").lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp")):
            continue
        cid = attachment_cid(a)
        if reply and cid and cid not in cids:   # תמונה מהמייל המצוטט
            continue
        path = workdir / f"reset_{hashlib.sha1(item.EntryID.encode()).hexdigest()[:8]}_{i}{Path(a.FileName).suffix.lower()}"
        a.SaveAsFile(str(path))
        pics.append(path)
    unread = []
    for path in pics:
        found, looks = [], False
        if engine:
            try:
                found, looks = read_safes_picture(path, engine)
            except Exception as ex:
                log(f"  (Reading a picture failed: {ex})")
        for f in found:
            add(f["device"], f["name"], path)
        if looks and not found:
            unread.append(path)
    if not out and not unread and pics and not (reply and engine):   # שום דבר לא נקרא: מראים את התמונה הגדולה ביותר (לא את הלוגו שבחתימה), ובלי קורא את כולן
        big = sorted((x for x in pics if x.stat().st_size > 4000), key=lambda x: -x.stat().st_size)
        unread = big[:1] if engine else [x for x in pics if x in big]
    for path in unread:
        out.append({"device": "", "name": "", "path": path})
    if not out and not reply and RESET_RE.search(subject):   # "תודה על האיפוס" בתשובה הוא לא בקשה חדשה
        out.append({"device": "", "name": "", "path": None})
    return out or None


def site_of_safe(device, plan):
    """שם האתר לפי מספר הכספת: מהתכנית, ואם אין, מארכיון השבועות."""
    hit = next((p for p in plan if dev_no(p.get("device")) == device), None)
    if hit:
        return clean(hit["site"])
    try:
        rows = viewer_rpc("lz_search", {"p_q": device}) or []
        return next((clean(r["item"].get("site")) for r in rows if dev_no((r.get("item") or {}).get("device")) == device), "")
    except Exception:
        return ""


def send_reset_mails():
    """איפוסים שסימנת "בוצע" באפליקציה (resets:mailreq) -> מייל אחד לאריאל לכל בקשה שלו.
    כל איפוס נשלח פעם אחת בלבד: נרשם גם במחשב (mailed_resets.json) וגם באתר (resets:mailed).
    צילום מ-Nayax שצורף באפליקציה (resets:shots) יוצא עם המייל. צורף אחרי שהמייל כבר יצא: מייל נוסף רק עם הצילום (resets:shotsmailed)."""
    req = viewer_rpc("lz_flag_get", {"p_key": "resets:mailreq"}) or {}
    if not req:
        return
    path = OUTPUT_DIR / "mailed_resets.json"
    remote = viewer_rpc("lz_flag_get", {"p_key": "resets:mailed"}) or {}
    shots = viewer_rpc("lz_flag_get", {"p_key": "resets:shots"}) or {}   # {id: {key, at}}
    shots_path = OUTPUT_DIR / "mailed_reset_shots.json"
    shots_remote = viewer_rpc("lz_flag_get", {"p_key": "resets:shotsmailed"}) or {}

    def saved(p):
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except FileNotFoundError:
            return {}
    mailed = {**remote, **saved(path)}
    shots_mailed = {**shots_remote, **saved(shots_path)}
    done = viewer_rpc("lz_flag_get", {"p_key": "resets:done"}) or {}
    items = (viewer_rpc("lz_flag_get", {"p_key": RESETS_KEY}) or {}).get("items") or []
    groups = {}
    for i in items:
        if i["id"] not in req or i["id"] not in done:
            continue
        shot = shots.get(i["id"])
        i["_shot"] = shot if shot and shots_mailed.get(i["id"]) != shot["at"] else None
        first = i["id"] not in mailed
        if first or i["_shot"]:
            groups.setdefault((i["id"].split("-")[0], first), []).append(i)
    for (mid, first), its in groups.items():
        pics = {}
        for i in its:
            if i["_shot"]:
                f = viewer_rpc("lz_form_get", {"p_key": i["_shot"]["key"]})
                if f and f.get("pdf"):
                    p = Path(tempfile.mkdtemp(prefix="lz_shot_")) / f"Nayax {i['device'] or i['date']}.jpg"
                    p.write_bytes(base64.b64decode(f["pdf"]))
                    pics[i["id"]] = p
                else:
                    log(f"  (The Nayax picture of {i['device']} is no longer on the site)")
        if not first:
            its = [i for i in its if i["id"] in pics]
            if not its:
                continue
        orig = next((m for _, m in RESET_MAILS if hashlib.sha1(m.EntryID.encode()).hexdigest()[:12] == mid), None)
        lines = [f"כספת {i['device']}" + (f", {i['site']}" if i.get("site") else "") if i.get("device") else
                 f"הבקשה מ-{i['date'][8:]}/{i['date'][5:7]} בשעה {i['at']}" for i in its]
        mail = outlook_app().CreateItem(0)
        mail.To = RESET_DONE_TO
        mail.Subject = "RE: " + base_subject(orig.Subject) if orig and base_subject(orig.Subject) else "איפוס כספות: בוצע"
        if os.name != "nt" and orig and orig.EntryID.startswith("<"):
            mail.InReplyTo = orig.EntryID
        head = "האיפוס בוצע:" if len(its) == 1 else "האיפוסים בוצעו:"
        if not first:
            head = "מצורף צילום מ-Nayax לאיפוס שבוצע:" if len(its) == 1 else "מצורפים צילומים מ-Nayax לאיפוסים שבוצעו:"
        elif pics:
            lines = [x + (" (מצורף צילום מ-Nayax)" if i["id"] in pics else "") for x, i in zip(lines, its)]
        for p in pics.values():
            mail.Attachments.Add(str(p))
        mail.HTMLBody = ("<div dir='rtl' style='font-family:Arial,sans-serif;font-size:11pt'><p>אריאל היי,</p><p>" + head + "</p><ul>" +
                         "".join(f"<li>{html.escape(x)}</li>" for x in lines) + "</ul><p>תודה,<br>איגור</p></div>")
        if os.name != "nt":   # ב-Outlook קביעת Body מוחקת את ה-HTML
            mail.Body = "אריאל היי,\n\n" + head + "\n" + "\n".join("- " + x for x in lines) + "\n\nתודה,\nאיגור"
        mail.Send()
        now = f"{dt.datetime.now().astimezone().isoformat(timespec='seconds')}"
        if first:
            mailed.update({i["id"]: now for i in its})
            path.write_text(json.dumps(mailed, ensure_ascii=False, indent=1), encoding="utf-8")
        if pics:
            shots_mailed.update({i["id"]: i["_shot"]["at"] for i in its if i["id"] in pics})
            shots_path.write_text(json.dumps(shots_mailed, ensure_ascii=False, indent=1), encoding="utf-8")
        log(f"✉ Reset done email sent to {RESET_DONE_TO}: " + ", ".join(i["device"] or "(no number)" for i in its) + (f", {len(pics)} Nayax pictures" if pics else ""))
    if mailed != remote:
        viewer_rpc("lz_flag_set", {"p_key": "resets:mailed", "p_value": mailed})
    if shots_mailed != shots_remote:
        viewer_rpc("lz_flag_set", {"p_key": "resets:shotsmailed", "p_value": shots_mailed})


# ================================================================ Serials typed by hand in the app (v1.76)
# איגור מוסיף סריאל בכרטיס (serials:manual), ואם לחץ "שמור ושלח לאריאל ולאלי" נרשם גם mail. הטבלה של אלי לא משתנה.
MANUAL_KEY = "serials:manual"
MANUAL_TO = "Ariel.Zakuta@brinksinc.com; Eli.Zarfati@brinksinc.com"   # איגור, 31/12: גם לאלי
MANUAL_SUBJECT = "עדכון כספת ללקוח"   # בלי המילה "סריאל", ומופיע ב-BRINKS_SKIP_SUBJECT: שתשובה של אריאל לא תיקרא כטבלת סריאלים


def load_manual():
    """הסריאלים שהוזנו באפליקציה. בלי חיבור: מה שנקרא בפעם הקודמת."""
    path = OUTPUT_DIR / "manual_serials.json"
    try:
        items = (viewer_rpc("lz_flag_get", {"p_key": MANUAL_KEY}) or {}).get("items") or []
        path.write_text(json.dumps(items, ensure_ascii=False, indent=1), encoding="utf-8")
        return items
    except Exception as ex:
        log(f"  (Reading the serials typed in the app failed: {ex})")
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return []


def match_manual(items, manual):
    """סריאל ידני -> המשימה שלו (items עם date, site, device, task, serial), והוא גובר על הסריאל של אלי. אותם כללים כמו manMatch באתר."""
    taken = set()
    same = lambda m: sorted((x for x in items if x["date"] == m["date"] and x["task"] == m["task"] and clean(x["site"]) == clean(m["site"])), key=lambda x: x.get("_o", 0))
    for m in sorted(manual, key=lambda m: not dev_no(m.get("device"))):
        days = lambda x: abs((dt.date.fromisoformat(x["date"]) - dt.date.fromisoformat(m["date"])).days)
        md = dev_no(m.get("device"))
        free = sorted((x for x in items if id(x) not in taken and x["task"] == m["task"]), key=days)
        hit = next((x for x in free if md and dev_no(x["device"]) == md and days(x) <= 21), None)
        if not hit:
            site = [x for x in free if clean(x["site"]) == clean(m["site"]) and days(x) <= 7]
            free_no = [x for x in site if not md or not dev_no(x["device"])]
            nth = same(m)[m.get("n") or 0:][:1]   # כמה כספות באותו אתר ויום בלי מספרים: אותו מקום באקסל
            hit = next((x for x in free_no if nth and x is nth[0]), free_no[0] if free_no else None)
            if not hit and len(site) == 1 and days(site[0]) == 0:
                hit = site[0]
        if hit:
            taken.add(id(hit))
            hit["serial"] = m["serial"]
    for x in items:
        x.pop("_o", None)
    return items


def send_manual_serials(manual):
    """סריאלים שלחצת עליהם "שמור ושלח" -> מייל אחד לאריאל ולאלי עם הלקוח, הכספת והסריאל.
    כל סריאל נשלח פעם אחת: נרשם גם במחשב (mailed_serials.json) וגם באתר (serials:mailed)."""
    asked = [m for m in manual if m.get("mail")]
    if not asked:
        return
    path = OUTPUT_DIR / "mailed_serials.json"
    remote = viewer_rpc("lz_flag_get", {"p_key": "serials:mailed"}) or {}
    try:
        local = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        local = {}
    mailed = {**remote, **local}
    todo = sorted((m for m in asked if (mailed.get(m["id"]) or {}).get("serial") != m["serial"]), key=lambda m: m["date"])
    if todo:
        rows = [[("לקוח", m["site"]), ("מספר כספת", m.get("device") or "—"), ("סריאל", m["serial"]),
                 ("משימה", f"{m['task']}, יום {day_label(m['date'])}")] for m in todo]
        head = "להלן הסריאל של הכספת ללקוח:" if len(todo) == 1 else "להלן הסריאלים של הכספות ללקוחות:"
        mail = outlook_app().CreateItem(0)
        mail.To = MANUAL_TO
        hello = "אריאל ואלי היי,"
        mail.Subject = f"{MANUAL_SUBJECT}: " + (clean(todo[0]["site"]) if len(todo) == 1 else f"{len(todo)} כספות")
        mail.HTMLBody = ("<div dir='rtl' style='font-family:Arial,sans-serif;font-size:11pt'><p>" + hello + "</p><p>" + head + "</p>" +
                         "".join("<p>" + "<br>".join(f"{k}: <b>{html.escape(v)}</b>" for k, v in r) + "</p>" for r in rows) + "<p>תודה,<br>איגור</p></div>")
        if os.name != "nt":   # ב-Outlook קביעת Body מוחקת את ה-HTML
            mail.Body = hello + "\n\n" + head + "\n\n" + "\n\n".join("\n".join(f"{k}: {v}" for k, v in r) for r in rows) + "\n\nתודה,\nאיגור"
        mail.Send()
        now = dt.datetime.now().astimezone().isoformat(timespec="seconds")
        mailed.update({m["id"]: {"serial": m["serial"], "at": now} for m in todo})
        path.write_text(json.dumps(mailed, ensure_ascii=False, indent=1), encoding="utf-8")
        log(f"✉ Serials email sent to {mail.To}: " + ", ".join(f"{m['site']} {m['serial']}" for m in todo))
    if mailed != remote:
        viewer_rpc("lz_flag_set", {"p_key": "serials:mailed", "p_value": mailed})


def handle_resets(plan_rows):
    """מיילים חדשים מאריאל עם בקשת איפוס -> משימות באתר. מה שכבר באתר לא נקרא שוב."""
    if not RESET_MAILS:
        return
    cur = viewer_rpc("lz_flag_get", {"p_key": RESETS_KEY}) or {}   # אם הקריאה נכשלת לא כותבים, כדי לא למחוק
    items, mails = cur.get("items") or [], cur.get("mails") or {}
    before = json.dumps([items, mails], sort_keys=True)
    oldest = (dt.date.today() - dt.timedelta(days=RESET_KEEP_DAYS)).isoformat()
    if any(i["date"] < oldest for i in items):   # איפוס שעוד לא סומן "בוצע" לא נמחק אף פעם
        done = viewer_rpc("lz_flag_get", {"p_key": "resets:done"}) or {}
        items = [i for i in items if i["date"] >= oldest or i["id"] not in done]
    mails = {k: v for k, v in mails.items() if v["date"] >= oldest}
    workdir = Path(tempfile.mkdtemp(prefix="lz_reset_"))
    plan, engine, asked = None, None, False
    for received, item in sorted(RESET_MAILS, key=lambda m: m[0]):
        mid = hashlib.sha1(item.EntryID.encode()).hexdigest()[:12]
        old = mails.get(mid)
        if old and not old.get("retry"):
            continue
        # הקורא נטען רק כשיש באמת בקשת איפוס, לא בשביל כל מייל של אריאל
        if not (RESET_RE.search(item.Subject or "") or RESET_RE.search(re.sub(r"<[^>]+>", " ", item.HTMLBody or ""))):
            continue
        if not asked:
            engine, asked = ocr_engine(), True
        if old and not engine:
            continue
        found = reset_request(received, item, workdir, engine)
        if not found:
            continue
        plan = parse_plan(plan_rows) if plan is None else plan
        day = received.date().isoformat()
        new, uploaded = [], {}
        for n, f in enumerate(found):
            it = {"id": f"{mid}-{f['device'] or 'x' + str(n)}", "date": day, "at": f"{received:%H:%M}", "from": clean(item.SenderName),
                  "device": f["device"], "site": (site_of_safe(f["device"], plan) if f["device"] else "") or f["name"]}
            if f["path"]:
                if f["path"] not in uploaded:
                    key = f"reset:{mid}-{len(uploaded)}"
                    try:
                        viewer_rpc("lz_form_put", {"p_key": key, "p_week": day, "p_name": f["path"].name,
                                                   "p_pdf_b64": base64.b64encode(f["path"].read_bytes()).decode()})
                        uploaded[f["path"]] = key
                    except Exception as ex:
                        log(f"  (Uploading the picture of a reset request failed: {ex})")
                if f["path"] in uploaded:
                    it["img"] = uploaded[f["path"]]
            new.append(it)
        items = [i for i in items if not i["id"].startswith(mid + "-")] + new
        mails[mid] = {"date": day}
        if not engine and any(not f["device"] for f in found):   # יש תמונה ואין קורא: ננסה שוב בהרצה הבאה
            mails[mid]["retry"] = True
        log(f"🔄 Reset request from {received:%d/%m %H:%M}: " + ", ".join(f"{i['device'] or '(number only in the picture)'} {i['site']}".strip() for i in new))
        if not old:
            notify(f"בקשת איפוס מאריאל: {len(new)} כספות" if len(new) > 1 else "בקשת איפוס מאריאל: כספת אחת",
                   ", ".join(i["device"] or "המספר בתמונה" for i in new) + f" ({received:%d/%m %H:%M})")
    if json.dumps([items, mails], sort_keys=True) != before:
        viewer_rpc("lz_flag_set", {"p_key": RESETS_KEY, "p_value": {"items": items, "mails": mails, "updated": f"{dt.datetime.now():%d/%m/%Y %H:%M}"}})
        log("✓ Reset tasks published to the site")


# ================================================================ Technician viewer
UPDATE_URL = "https://raw.githubusercontent.com/melmanigor/lz-viewer/main/sync/"
UPDATE_FILES = ["sync_schedule.py", "mail_imap.py", "schedule_template.html", "README.md"]   # viewer_config.json וקבצי ה-bat לא מתעדכנים


SITE_URL = "https://melmanigor.github.io/lz-viewer/"


def open_schedule(local_file):
    """פותח את הלוז. אם הלוז מתפרסם לאתר, פותחים את האתר (אותו מראה כמו באפליקציה, תמיד הגרסה האחרונה)."""
    if VIEWER_CONFIG.exists():
        webbrowser.open(SITE_URL)
    else:
        webbrowser.open(local_file.as_uri())


def self_update():
    """מוריד את הגרסה האחרונה של הקבצים מ-GitHub (חינם). אם הסקריפט עצמו השתנה, מריץ את עצמו מחדש."""
    import urllib.request
    changed = []
    for name in UPDATE_FILES:
        try:
            with urllib.request.urlopen(UPDATE_URL + name, timeout=15) as r:
                new = r.read()
            if r.status != 200 or not new:
                continue
            if name.endswith(".py"):
                compile(new, name, "exec")        # לא מחליפים בקובץ שבור
            old_path = HERE / name
            if old_path.exists() and old_path.read_bytes() == new:
                continue
            tmp = old_path.with_suffix(old_path.suffix + ".new")
            tmp.write_bytes(new)
            os.replace(tmp, old_path)
            changed.append(name)
        except Exception as ex:
            log(f"  (Update check for {name} failed, keeping the current version: {ex})")
    if changed:
        log("⬆ Auto-updated: " + ", ".join(changed))
    if "sync_schedule.py" in changed:
        import subprocess   # ב-Windows עדיף להריץ ולחכות מאשר execv
        sys.exit(subprocess.call([sys.executable, str(HERE / "sync_schedule.py"), "--no-update"] + sys.argv[1:]))


VIEWER_CONFIG = HERE / "viewer_config.json"   # כתובת Supabase, מפתח ציבורי וקוד אדמין. לא לשתף.


def publish_to_viewer(plan_rows, email_rows, source, manual=()):
    """מעלה את הלוז לקישור של הטכנאי. רק הקוד של האדמין (אצלך) יכול לעדכן."""
    try:
        cfg = json.loads(VIEWER_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        log("  (No viewer_config.json, so the schedule was not published to the site)")
        return
    import urllib.request
    body = json.dumps({"p_token": cfg["admin_token"],
                       "p_data": {"plan": plan_rows, "email": email_rows, "source": source}},
                      ensure_ascii=False, default=str).encode()
    req = urllib.request.Request(cfg["supabase_url"].rstrip("/") + "/rest/v1/rpc/lz_put", data=body,
                                 headers={"apikey": cfg["key"], "Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            r.read()
        log("✓ Schedule published to the site")
    except Exception as ex:
        log(f"! Publishing to the site failed: {ex}")
    archive_weeks(cfg, plan_rows, email_rows, source, manual)


EILAT_STREET = re.compile(r"(אח[\"״']?י|רח['׳]?|רחוב|שד['׳]?|שדרות|דרך|כיכר|סמטת)\s*אילת|אילת\s*\d")


def is_coin_only(p):
    """CDS508 = מכלול מטבעות בלבד, לא כספת."""
    return bool(re.fullmatch(r"CDS\s*-?\s*508", re.sub(r"\+?\s*מטבעות", "", str(p.get("model") or "")).strip(), re.I))


def is_eilat(p):
    """האתר או העיר הם אילת. רחוב בשם אילת בעיר אחרת (אח"י אילת 7 קרית חיים) לא נחשב."""
    return "אילת" in f"{p.get('site', '')} {p.get('region', '')}" or "אילת" in EILAT_STREET.sub("", str(p.get("address") or ""))


def week_of(d):
    x = dt.date.fromisoformat(d)
    return (x - dt.timedelta(days=(x.weekday() + 1) % 7)).isoformat()   # השבוע מתחיל ביום ראשון


def gap_sig(gs):
    return ",".join(sorted(dev_no(g["plan"]["device"]) or clean(g["plan"]["site"]) for g in gs))


def sync_sent_flag(gaps, since):
    """אם מייל פערים נשלח מ-Outlook אחרי שהגיע מייל הסריאלים, הכפתור באתר הופך לאפור ('נשלח') אצל שניכם."""
    try:
        cfg = json.loads(VIEWER_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return
    if not mail_backend():
        return
    import urllib.request
    try:
        sent = outlook_app().GetNamespace("MAPI").GetDefaultFolder(5).Items
        sent.Sort("[SentOn]", True)
        last = None
        for i, it in enumerate(sent):
            if i > 300:
                break
            if (getattr(it, "Subject", "") or "").startswith("פערים בסריאלים לכספות"):
                t = it.SentOn
                last = dt.datetime(t.year, t.month, t.day, t.hour, t.minute)
                break
    except Exception as ex:
        log(f"  (Checking Sent Items failed: {ex})")
        return
    if not last or (since and last < since):
        return

    def call(name, body):
        req = urllib.request.Request(cfg["supabase_url"].rstrip("/") + "/rest/v1/rpc/" + name,
                                     data=json.dumps(body, ensure_ascii=False).encode(),
                                     headers={"apikey": cfg["key"], "Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=20) as r:
            t = r.read()
            return json.loads(t) if t else None
    for w in sorted({week_of(g["plan"]["date"]) for g in gaps}):
        sig = gap_sig([g for g in gaps if week_of(g["plan"]["date"]) == w])
        try:
            cur = call("lz_flag_get", {"p_token": cfg["admin_token"], "p_key": f"gapsmail:{w}"})
            if cur and cur.get("sig") == sig:
                continue
            call("lz_flag_set", {"p_token": cfg["admin_token"], "p_key": f"gapsmail:{w}",
                                 "p_value": {"sig": sig, "at": last.isoformat(), "by": "outlook"}})
            log(f"✓ Gaps email was sent on {last:%d/%m %H:%M}. The site button is marked as sent")
        except Exception as ex:
            log(f"  (Marking as sent on the site failed: {ex})")


def archive_weeks(cfg, plan_rows, email_rows, source, manual=()):
    """שומר כל שבוע שיש לו מייל סריאלים בארכיון, לחיפוש לפי אתר, מספר כספת או סריאל."""
    import urllib.request
    plan, pairs = match_pairs(plan_rows, email_rows)
    matched = {pi for pi, _ in pairs if pi >= 0}
    items = []
    for pi, e in pairs:   # האקסל קובע: יום, אתר ומספר כספת מהתכנית; הסריאל מהמייל
        p = plan[pi] if pi >= 0 else {}
        items.append({"date": p.get("date") or e["date"], "site": p.get("site") or clean(e.get("site")),
                      "device": p.get("device") or clean(e.get("device")), "model": p.get("model") or clean(e.get("model")),
                      "task": p.get("task") or norm_task(e.get("task")), "serial": clean(e.get("serial")), "_o": pi if pi >= 0 else 10**6 + len(items)})
    for i, p in enumerate(plan):
        if i not in matched:
            items.append({"date": p["date"], "site": p["site"], "device": p["device"], "model": p["model"], "task": p["task"], "serial": "", "_o": i})
    match_manual(items, manual)
    weeks = sorted({week_of(e["date"]) for e in email_rows if e.get("date")})
    header, done = plan_rows[0], 0
    for w in weeks:
        end = (dt.date.fromisoformat(w) + dt.timedelta(days=7)).isoformat()
        in_w = lambda d: w <= d < end
        wk_plan, cur = [header], None
        for r in plan_rows[1:]:
            d = serial_to_date(r[0] if r else None)
            if d:
                cur = d
            if cur and in_w(cur):
                wk_plan.append(r)
        data = {"plan": wk_plan, "email": [e for e in email_rows if in_w(e["date"])],
                "items": [x for x in items if in_w(x["date"])], "source": source}
        body = json.dumps({"p_token": cfg["admin_token"], "p_week": w, "p_data": data}, ensure_ascii=False, default=str).encode()
        req = urllib.request.Request(cfg["supabase_url"].rstrip("/") + "/rest/v1/rpc/lz_archive", data=body,
                                     headers={"apikey": cfg["key"], "Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                r.read()
            done += 1
        except Exception as ex:
            log(f"! Archiving week {w} failed: {ex}")
    if done:
        log(f"✓ Archived {done} weeks")


# ================================================================ Output
def build_page(plan_rows, email_rows, source):
    t = TEMPLATE.read_text(encoding="utf-8")
    dump = lambda o: json.dumps(o, ensure_ascii=False, default=str).replace("</", "<\\/")
    t = t.replace("/*__PLAN__*/[]", dump(plan_rows)).replace("/*__EMAIL__*/[]", dump(email_rows))
    t = t.replace("/*__SOURCE__*/{}", dump(source))
    return t


# ---------- SAFES (מלאי הכספות, Firebase safesmanager): בדיקת מלאי ביום ראשון ----------
SAFES_API_KEY = "AIzaSyADKnPSG7zHuQn5HAu_NteM8lKK1OTZUjM"
SAFES_DOCS = "https://firestore.googleapis.com/v1/projects/safesmanager/databases/(default)/documents/safes"


def norm_serial(s):
    return re.sub(r"[^0-9A-Z]", "", str(s or "").upper())


def safes_inventory():
    """כל הכספות מ-SAFES: {סריאל מנורמל: [(isArchived, dispatchType, dispatchedAt date)]}. None אם אין חיבור."""
    import urllib.request
    try:
        req = urllib.request.Request("https://identitytoolkit.googleapis.com/v1/accounts:signUp?key=" + SAFES_API_KEY,
                                     data=b'{"returnSecureToken":true}', headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=20) as r:
            tok = json.loads(r.read())["idToken"]
        inv, page = {}, ""
        while True:
            req = urllib.request.Request(SAFES_DOCS + "?pageSize=300" + (f"&pageToken={page}" if page else ""),
                                         headers={"Authorization": "Bearer " + tok})
            with urllib.request.urlopen(req, timeout=30) as r:
                res = json.loads(r.read())
            for d in res.get("documents", []):
                f = d.get("fields", {})
                val = lambda k: next(iter(f.get(k, {}).values()), None)
                k = norm_serial(val("serialNumber"))
                if k:
                    at = str(val("dispatchedAt") or "")[:10]
                    inv.setdefault(k, []).append((val("isArchived") is True, val("dispatchType"), at))
            page = res.get("nextPageToken", "")
            if not page:
                return inv
    except Exception as ex:
        log(f"! SAFES check skipped (no connection): {ex}")
        return None


def not_in_stock(inv, serial, date):
    """כמו באתר: במלאי, או יצא ללקוח הזה (עד 14 יום לפני המשימה) = בסדר. אחרת צריך לקלוט מחדש ב-SAFES."""
    k = norm_serial(serial)
    docs = inv.get(k) or inv.get(k.lstrip("0")) or []
    if any(not arch for arch, _, _ in docs):
        return False
    since = (dt.date.fromisoformat(date) - dt.timedelta(days=14)).isoformat()
    return not any(arch and typ != "destruction" and at and at >= since for arch, typ, at in docs)


def main():
    ap = argparse.ArgumentParser(description="לוז התקנות שבועי מ-Outlook")
    ap.add_argument("--plan", help="קובץ תכנית התקנות מקומי (במקום Outlook)")
    ap.add_argument("--email-html", help="קובץ HTML של מייל ברינקס (במקום Outlook)")
    ap.add_argument("--email-image", nargs="*", help="צילום/י מסך של מייל ברינקס (במקום Outlook)")
    ap.add_argument("--auto", action="store_true", help="הרצה ברקע: בלי שאלות, רק התראות")
    ap.add_argument("--force", action="store_true", help="לבנות מחדש גם אם לא היה שינוי")
    ap.add_argument("--no-open", action="store_true", help="לא לפתוח את הדפדפן בסוף")
    ap.add_argument("--no-update", action="store_true", help="לא לבדוק עדכונים ב-GitHub")
    ap.add_argument("--login", action="store_true", help="לינוקס: כניסה לתיבת המייל של העבודה (פעם אחת)")
    args = ap.parse_args()
    if args.login:
        import mail_imap
        mail_imap.Auth(MAIL_LOGIN).login(say=log)
        return
    if not args.no_update:
        self_update()

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    workdir = Path(tempfile.mkdtemp(prefix="lz_"))

    plan_extra = []   # תוכניות של יום אחד (למשל רק יום ראשון) שנכנסות מעל התכנית המלאה
    manual_email = bool(args.email_html or args.email_image)
    if args.plan or manual_email:
        # העלאה ידנית: מה שנתת כקובץ גובר. מה שלא נתת נמשך מ-Outlook (אם אפשר).
        plan_path = Path(args.plan) if args.plan else None
        brinks = {"html": Path(args.email_html).read_text(encoding="utf-8", errors="ignore") if args.email_html else "",
                  "images": [Path(p) for p in (args.email_image or [])], "received": dt.datetime.now(),
                  "subject": "העלאה ידנית"} if manual_email else None
        if not plan_path or not brinks:
            try:
                o_plan, o_extra, o_brinks = fetch_from_outlook(workdir)
                if not plan_path:
                    plan_path, plan_extra = o_plan, o_extra
                brinks = brinks or o_brinks
                log("✓ The part not uploaded manually was taken from Outlook")
            except BaseException as ex:
                log(f"  (Could not read Outlook: {ex})")
    else:
        plan_path, plan_extra, brinks = fetch_from_outlook(workdir)

    plan_rows = load_plan_rows(plan_path) if plan_path else [["תאריך", "יום", "שם אתר"]]
    TEMP_DAYS.clear()
    if plan_path and plan_path.suffix == ".json":
        TEMP_DAYS.update(plan_days(plan_rows))
    for p in plan_extra:
        extra, from_body = load_plan_rows(p), p.suffix == ".json"
        if from_body:
            TEMP_DAYS.update(plan_days(extra) - plan_days(plan_rows))
        plan_rows = merge_plan(plan_rows, extra, only_new=from_body)
    email_rows = []
    if brinks:
        email_rows = rows_from_html(brinks["html"])
        if email_rows:
            log(f"✓ Read {len(email_rows)} rows from the email table")
            add_other_days(email_rows, brinks["received"], brinks.get("older_tables") or [])
            fill_serials(email_rows, brinks.get("older_html") or [])
            newer = brinks.get("newer_html") or []
            apply_text_updates(email_rows, newer + [brinks["html"]] + (brinks.get("older_html") or []), len(newer) + 1,
                               {dev_no(p["device"]) for p in parse_plan(plan_rows)} - {""})
        elif brinks["images"]:
            email_rows = rows_from_images(brinks["images"])
            if email_rows:
                log(f"✓ Read {len(email_rows)} rows from the image")
    email_rows = keep_tasks(email_rows)
    # למה אין סריאלים? נכתב גם בראש הלוז, כדי שלא תצטרך לחפש בלוג.
    email_note = ""
    if not brinks:
        email_note = "לא נמצא מייל סריאלים מברינקס, לכן הכול מסומן 'ממתין לסריאל'."
    elif not email_rows:
        email_note = (f"נמצא המייל '{brinks['subject']}', אבל הטבלה בו היא תמונה ואין מפתח לקריאת תמונות (ANTHROPIC_API_KEY)."
                      if brinks["images"] and not os.environ.get("ANTHROPIC_API_KEY") else
                      f"נמצא המייל '{brinks['subject']}', אבל לא הצלחתי לקרוא ממנו את טבלת הסריאלים.")
    if email_note:
        log("! " + email_note)
        notify("לוז התקנות: אין סריאלים", email_note)

    local = not outlook_available()   # בלי Outlook (למשל בבדיקה): לא מושכים תשובות ולא פותחים טיוטה

    # תשובות של ברינקס למייל הפערים: מספרי כספת חסרים נכנסים ללוז אוטומטית. באפליקציה אפשר להחליף ביניהם או לבטל.
    if not local and email_rows and VIEWER_CONFIG.exists():
        consume_reply_decisions(email_rows)
    apply_reply_devices(email_rows)
    if not local and plan_path and email_rows:
        try:
            handle_replies(plan_rows, email_rows, args.auto)
            apply_reply_devices(email_rows)   # מה שנקלט עכשיו נכנס כבר להרצה הזו
        except Exception as ex:
            log(f"! Checking Brinks replies failed: {ex}")

    if not local and VIEWER_CONFIG.exists():   # בקשות איפוס מאריאל: משימה ביום שבו נשלח המייל. לא תלוי בלוז עצמו
        try:
            handle_resets(plan_rows)
        except Exception as ex:
            log(f"! Checking reset requests failed: {ex}")
        try:
            send_reset_mails()
        except Exception as ex:
            log(f"! Sending the reset done email failed, will try again next run: {ex}")
    manual = []
    if not local and VIEWER_CONFIG.exists():
        manual = load_manual()
        try:
            send_manual_serials(manual)
        except Exception as ex:
            log(f"! Sending the serials email failed, will try again next run: {ex}")

    # אותה תכנית, אותו מייל ואותם שינויים מאושרים כמו בריצה הקודמת? לא בונים מחדש ולא שואלים שוב.
    import hashlib
    overrides = load_overrides()
    fp = hashlib.sha256((plan_path.read_bytes() if plan_path else b"") + b"".join(p.read_bytes() for p in plan_extra) + TEMPLATE.read_bytes() + Path(__file__).read_bytes() +
                        json.dumps([email_rows, overrides, [[m["id"], m["serial"], m["date"]] for m in manual]], ensure_ascii=False, sort_keys=True, default=str).encode()).hexdigest()
    state_file = OUTPUT_DIR / ".last_run.json"
    try:
        last = json.loads(state_file.read_text(encoding="utf-8"))
    except Exception:
        last = {}
    if not args.force and last.get("fp") == fp and Path(last.get("out", "")).exists():
        log(f"= No change since the last run ({last.get('at')})." + ("" if args.no_open else " Opening the current schedule."))
        if not local and plan_path:   # טפסי סיור חדשים יכולים להגיע גם כשהלוז לא השתנה
            try:
                handle_forms(plan_rows, args.auto)
            except Exception as ex:
                log(f"! Checking signed survey forms failed: {ex}")
        if not args.no_open:
            open_schedule(Path(last["out"]))
        return

    now = dt.datetime.now()
    source = {
        "planName": " + ".join(p.name for p in [plan_path, *plan_extra]) if plan_path else "",
        "emailName": f"{brinks['subject']} ({brinks['received']:%d/%m %H:%M})" if brinks else "",
        "note": email_note,
        "banner": (f"הועלה ידנית ב-{now:%d/%m/%Y %H:%M}." if (args.plan or manual_email) else f"נמשך מ-Outlook ב-{now:%d/%m/%Y %H:%M}.") + (f" כולל {len(overrides)} שינויים שאישרת מתשובות ברינקס." if overrides else ""),
        "overrides": overrides,
        "tempDays": sorted(TEMP_DAYS),
    }
    out = OUTPUT_DIR / f"לוז התקנות {now:%Y-%m-%d}.html"
    out.write_text(build_page(plan_rows, email_rows, source), encoding="utf-8")
    log(f"✓ Schedule saved: {out}")
    state_file.write_text(json.dumps({"fp": fp, "out": str(out), "at": f"{now:%d/%m %H:%M}"}, ensure_ascii=False), encoding="utf-8")
    if plan_path:   # גם בהעלאה ידנית, וגם בלי סריאלים (הטכנאי רואה לפחות את הלוז): מתעדכן אצל הטכנאי ונשמר בארכיון
        publish_to_viewer(plan_rows, email_rows, {k: v for k, v in source.items() if k != "banner"}, manual)
    if not args.no_open:
        open_schedule(out)

    # כספת לאילת באחד הימים: צריך להכין אותה עד יום ראשון של אותו שבוע
    if plan_path:
        today = dt.date.today().isoformat()
        eilat = [p for p in parse_plan(plan_rows) if is_eilat(p) and p["date"] >= today
                 and week_of(p["date"]) >= today]   # מיום שני של אותו שבוע הכספת כבר הוכנה, אין צורך להזכיר
        for w in sorted({week_of(p["date"]) for p in eilat}):
            ps = [p for p in eilat if week_of(p["date"]) == w]
            sun = dt.date.fromisoformat(w)
            coins = [p for p in ps if is_coin_only(p)]
            what = "מכלול מטבעות לאילת" if len(coins) == len(ps) else "כספת / מכלול מטבעות לאילת" if coins else "כספת לאילת"
            log(f"🔔 Eilat {'coin unit' if len(coins) == len(ps) else 'safe'} ({len(ps)}): prepare by Sunday {sun.day}/{sun.month}")
            for p in ps:
                log(f"   - {p['date'][8:]}/{p['date'][5:7]} {p['site']} | {p['task']} | {'coin unit only' if is_coin_only(p) else 'safe'} {p['device'] or '—'}")
            if args.auto:   # בהרצה רגילה ההודעה קופצת באתר אחרי הכניסה
                notify(f"{what}: להכין עד יום ראשון {sun.day}/{sun.month}",
                       ", ".join(f"{p['site']} ({day_label(p['date'])})" for p in ps[:3]))

    # יום ראשון: כספת של השבוע שהסריאל שלה לא במלאי SAFES (למשל עדיין רשומה כיצאה ללקוח קודם) צריך לקלוט מחדש ב-SAFES
    if email_rows and dt.date.today().weekday() == 6:
        today = dt.date.today().isoformat()
        typed = match_manual([{**e, "task": norm_task(e.get("task")), "site": clean(e.get("site")), "device": clean(e.get("device")), "_o": i}
                              for i, e in enumerate(email_rows) if e.get("date")], manual)
        rows = [e for e in typed if week_of(e["date"]) == week_of(today) and e["date"] >= today
                and norm_task(e.get("task")) in GAPS_TASKS and (e.get("serial") or "").strip() and not is_coin_only(e)]
        inv = safes_inventory() if rows else None
        if inv is not None:
            miss = [e for e in rows if not_in_stock(inv, e["serial"], e["date"])]
            if miss:
                log(f"📦 {len(miss)} safes this week are not in SAFES stock (enter them again in SAFES):")
                for e in miss:
                    log(f"   - {e['date'][8:]}/{e['date'][5:7]} {e['site']} | serial {e['serial']}")
                if args.auto:
                    notify(f"{len(miss)} כספות השבוע לא במלאי SAFES" if len(miss) > 1 else "כספת השבוע לא במלאי SAFES",
                           "להוסיף ל-SAFES מהלוז: " + ", ".join(f"{e['serial']} ({e['site']})" for e in miss[:3]))
            else:
                log("✓ SAFES: all safes of this week are in stock")

    if plan_path and email_rows:
        # התקנה/החלפה שבאקסל ולא במייל הסריאלים: נשארות בלוז באותו יום, ומודיעים לך.
        plan, pairs = match_pairs(plan_rows, email_rows)
        matched = {pi for pi, _ in pairs if pi >= 0}
        missing = [p for i, p in enumerate(plan) if i not in matched and missing_in_email(p, email_rows)]
        if missing:
            log(f"! {len(missing)} Excel tasks are missing in the serials email (added on their Excel day):")
            for p in missing:
                log(f"   - {p['date'][8:]}/{p['date'][5:7]} {p['site']} | {p['task']} | safe {p['device'] or '—'}")
        gaps = find_gaps(plan_rows, email_rows)
        if gaps and not local:
            sync_sent_flag(gaps, brinks.get("received") if brinks else None)
        if not gaps:
            log("✓ No gaps in safe numbers or days. No email prepared.")
        else:
            log(f"! Found {len(gaps)} gaps:")
            for g in gaps:
                log(f"   - {g['plan']['site']}" + (" | different safe number" if g["dev"] else "") + (" | different day" if g["day"] else "")
                    + (" | missing in serials email" if g.get("missing") else "") + (" | safe number missing in table" if g.get("nodev") else "")
                    + (" | no safe number in Excel or table" if g.get("nodev_both") else ""))
            names = ", ".join(g["plan"]["site"] for g in gaps[:3]) + ("…" if len(gaps) > 3 else "")
            notify(f"לוז התקנות: {len(gaps)} פערים מול ברינקס", names)
            if args.auto:
                log(f"  (Background run: to approve the gaps email, run {RUN_CMD})")
            elif local:
                prev = OUTPUT_DIR / f"מייל פערים {now:%Y-%m-%d}.html"
                prev.write_text("<!doctype html><meta charset='utf-8'>" + gaps_email_html(gaps), encoding="utf-8")
                log(f"  (Local mode: email saved for preview at {prev}, not opened in Outlook)")
            else:
                ans = input(f"Prepare gaps email to {GAPS_EMAIL_TO}? It opens in Outlook for your approval and is never sent by itself (y/n): ").strip()
                if ans in ("כ", "כן", "y", "yes", "Y"):
                    open_gaps_draft(gaps)
                else:
                    log("No email prepared.")

    if not local and plan_path:   # טפסי סיור חתומים -> מדפסת (רק אחרי אישור)
        try:
            handle_forms(plan_rows, args.auto)
        except Exception as ex:
            log(f"! Checking signed survey forms failed: {ex}")


# ================================================================ Signed survey forms -> printer
FORMS_SKIP_FOLDERS = {3, 4, 5, 16, 23}   # פריטים שנמחקו, תיבת דואר יוצא, פריטים שנשלחו, טיוטות, דואר זבל


def _tokens(t):
    return [w for w in re.split(r"[\s\-–_(),.'\"״׳/]+", str(t or "")) if len(w) >= 2 and not w.isdigit()]


SUBJ_SITE_RE = re.compile(r"אתר\s+(.+?)(?:\s+לשירות\b|\s*\(|\s+-?\s*לקוח\b|\.pdf$|$)")
FORM_FILLER = {"לוודא", "הקמת", "משימה", "סניף", "לשירות"}


def _words(t):
    return {w.lower() for w in _tokens(t)}


def form_matches(subject, p):
    """טופס שייך למשימה רק אם זה בדיוק אותו אתר (איגור, 3/12: נשלח טופס של שופרסל ויצמן במקום רוטשילד).
    1. מספר הכספת מופיע בנושא -> שייך.
    2. אחרת לפי שם: כל מילה בשם האתר שבנושא חייבת להופיע בשם האתר או בכתובת באקסל
       (ויצמן לא מופיע ב"שופרסל שלי רוטשילד כפר סבא" -> לא שייך),
       וכל מילה בשם האתר באקסל חייבת להופיע בנושא (מילים שלמות, לא חלק ממילה)."""
    m = SUBJ_SITE_RE.search(subject)
    if m:   # שם אתר אחר בנושא -> לא שייך, גם אם מופיע בו מספר
        form_site = {w for w in _words(m.group(1)) - FORM_FILLER - {"compusafe"} if not w.isdigit()}
        if not form_site <= (_words(p["site"]) | _words(p.get("address") or "")):
            return False
    dn = re.sub(r"\D", "", str(p.get("device") or ""))
    if len(dn) >= 4 and dn in re.findall(r"\d{4,}", subject):
        return True
    plan_site = _words(p["site"]) - FORM_FILLER
    if len(plan_site) < 2:
        return False
    subj_all = _words(subject)
    if not plan_site <= subj_all:
        return False
    return bool(m)   # לא מזהים את שם האתר בנושא: לא שולחים, עדיף "חסר" מטופס של אתר אחר


def forms_store_folders(ns):
    """כל התיקיות בתיבת הדואר (Inbox, Archive, תתי-תיקיות...), חוץ מנשלחו/טיוטות/נמחקו/זבל."""
    skip = set()
    for n in FORMS_SKIP_FOLDERS:
        try:
            skip.add(ns.GetDefaultFolder(n).EntryID)
        except Exception:
            pass
    root = ns.GetDefaultFolder(6).Parent
    def walk(folder):
        try:
            if folder.EntryID in skip:
                return
        except Exception:
            return
        yield folder
        try:
            for sub in folder.Folders:
                yield from walk(sub)
        except Exception:
            return
    for sub in root.Folders:
        yield from walk(sub)


def form_key(p):
    """אותו מפתח כמו באתר: מספר כספת (ספרות בלבד), ואם אין, שם האתר."""
    return re.sub(r"\D", "", str(p.get("device") or "")) or re.sub(r"\s+", " ", str(p.get("site") or "")).strip()


def find_forms(plan_rows):
    """טפסי סיור חתומים (PDF) של כספות שמותקנות/מוחלפות השבוע והשבוע הבא.
    מחזיר (טפסים חדשים שעוד לא נשלחו להדפסה, משימות השבוע שאין להן טופס בכלל)."""
    today = dt.date.today()
    start = today - dt.timedelta(days=(today.weekday() + 1) % 7)            # יום ראשון של השבוע הזה
    end = start + dt.timedelta(days=13)                                       # שבת של השבוע הבא (איגור, 2/12: גם השבוע הבא)
    tasks = [p for p in parse_plan(plan_rows) if today.isoformat() <= p["date"] <= end.isoformat()   # ימים שעברו לא רלוונטיים
             and not re.fullmatch(r"CDS\s*-?\s*508", re.sub(r"\+?\s*מטבעות", "", str(p.get("model") or "")).strip(), re.I)]   # מכלול מטבעות בלבד: אין טופס סיור
    if not tasks:
        return [], [], {}
    done = printed_forms()
    remote = remote_forms_status({week_of(p["date"]) for p in tasks})
    ns = outlook_app().GetNamespace("MAPI")
    since = dt.datetime.now() - dt.timedelta(days=FORMS_DAYS_BACK)
    cands = []
    for folder in forms_store_folders(ns):
        try:   # סינון לפי נושא בצד של Outlook (מהיר, ולא תלוי בפורמט תאריך)
            items = folder.Items.Restrict("@SQL=\"urn:schemas:httpmail:subject\" LIKE '%סיור%'")
        except Exception:
            continue
        for item in items:
            try:
                if getattr(item, "Class", None) != 43:
                    continue
                rt = item.ReceivedTime
                received = dt.datetime(rt.year, rt.month, rt.day, rt.hour, rt.minute)
                if received >= since:
                    cands.append((received, item))
            except Exception:
                continue
    cands.sort(key=lambda c: c[0], reverse=True)   # מהחדש לישן: לכל משימה הטופס האחרון
    found, covered, status = [], set(), {}
    for received, item in cands:
        subject = item.Subject or ""
        rows = [k for k, p in enumerate(tasks) if k not in covered and form_matches(subject, p)]
        if not rows:
            continue
        try:
            pdfs = [item.Attachments.Item(i + 1) for i in range(item.Attachments.Count)
                    if (item.Attachments.Item(i + 1).FileName or "").lower().endswith(".pdf")]
        except Exception:
            pdfs = []
        if not pdfs:
            continue
        covered.update(rows)
        # כבר נשלח להדפסה ממחשב אחר (למשל Windows לפני המעבר ללינוקס): לפי מה שמופיע באתר, אותו טופס מאותו יום
        sent_elsewhere = [remote.get(form_key(tasks[k])) for k in rows]
        if item.EntryID not in done and all(r and r.get("st") == "sent" and r.get("form") == f"{received:%d/%m/%Y}" for r in sent_elsewhere):
            done[item.EntryID] = {"device": tasks[rows[0]].get("device") or "—", "site": tasks[rows[0]]["site"],
                                  "at": sent_elsewhere[0].get("at", ""), "elsewhere": True}
            save_printed_forms(done)
        for k in rows:
            st = {"st": "sent", "at": done[item.EntryID].get("at", "")} if item.EntryID in done else {"st": "new"}
            status[form_key(tasks[k])] = {**st, "form": f"{received:%d/%m/%Y}", "week": week_of(tasks[k]["date"]),
                                          "_eid": item.EntryID, "_pdf": pdfs[0]}
        if item.EntryID in done:
            continue
        p = tasks[rows[0]]
        found.append({"item": item, "pdf": pdfs[0], "device": p.get("device") or "—", "plan": p, "received": received})
    missing = [p for k, p in enumerate(tasks) if k not in covered]
    for p in missing:
        status[form_key(p)] = {"st": "missing", "week": week_of(p["date"])}
    return sorted(found, key=lambda f: f["plan"]["date"]), sorted(missing, key=lambda p: p["date"]), status


def publish_forms_status(status):
    """מעלה לאתר, לכל התקנה של השבוע, אם הטופס החתום נשלח להדפסה או חסר (מפתח forms:<שבוע>)."""
    try:
        cfg = json.loads(VIEWER_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return
    import urllib.request
    for week in sorted({v.get("week") for v in status.values() if v.get("week")}):
        items = {k: {kk: vv for kk, vv in v.items() if kk != "week" and not kk.startswith("_")} for k, v in status.items() if v.get("week") == week}
        body = {"p_token": cfg["admin_token"], "p_key": f"forms:{week}",
                "p_value": {"items": items, "updated": f"{dt.datetime.now():%d/%m/%Y %H:%M}"}}
        try:
            req = urllib.request.Request(cfg["supabase_url"].rstrip("/") + "/rest/v1/rpc/lz_flag_set",
                                         data=json.dumps(body, ensure_ascii=False).encode(),
                                         headers={"apikey": cfg["key"], "Content-Type": "application/json"})
            urllib.request.urlopen(req, timeout=20).read()
            log(f"✓ Survey forms status published to the site (week {week[8:]}/{week[5:7]})")
        except Exception as ex:
            log(f"  (Publishing survey forms status failed: {ex})")


def upload_forms(status):
    """שומר את ה-PDF של כל טופס שנמצא באתר, כדי שאפשר יהיה לפתוח אותו מהכרטיס (רק למי שמחובר)."""
    try:
        cfg = json.loads(VIEWER_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return
    import urllib.request
    import tempfile
    path = OUTPUT_DIR / "uploaded_forms.json"
    try:
        up = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        up = {}
    tmp = Path(tempfile.mkdtemp())
    for key, v in status.items():
        if not v.get("_pdf"):
            continue
        if up.get(key) == v["_eid"]:
            v["pdf"] = True
            continue
        try:
            p = tmp / "form.pdf"
            v["_pdf"].SaveAsFile(str(p))
            data = p.read_bytes()
            if len(data) > 15 * 1024 * 1024:
                log(f"  (Form for {key} is too big to attach in the app: {len(data) // 1024 // 1024} MB)")
                continue
            body = {"p_token": cfg["admin_token"], "p_key": key, "p_week": v.get("week", ""),
                    "p_name": v["_pdf"].FileName, "p_pdf_b64": base64.b64encode(data).decode()}
            req = urllib.request.Request(cfg["supabase_url"].rstrip("/") + "/rest/v1/rpc/lz_form_put",
                                         data=json.dumps(body, ensure_ascii=False).encode(),
                                         headers={"apikey": cfg["key"], "Content-Type": "application/json"})
            urllib.request.urlopen(req, timeout=120).read()
            up[key] = v["_eid"]
            v["pdf"] = True
            log(f"  ✓ Form attached in the app: {key}")
        except Exception as ex:
            log(f"  (Attaching form {key} in the app failed: {ex})")
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(up, ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception:
        pass


def printed_forms():
    try:
        return json.loads((OUTPUT_DIR / "printed_forms.json").read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_printed_forms(done):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    (OUTPUT_DIR / "printed_forms.json").write_text(json.dumps(done, ensure_ascii=False, indent=1), encoding="utf-8")


def remote_forms_status(weeks):
    """מצב הטפסים כפי שפורסם לאתר (מכל מחשב). כך טופס שכבר הודפס לא נשלח שוב אחרי מעבר מחשב."""
    try:
        cfg = json.loads(VIEWER_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return {}
    import urllib.request
    out = {}
    for w in sorted(weeks):
        try:
            req = urllib.request.Request(cfg["supabase_url"].rstrip("/") + "/rest/v1/rpc/lz_flag_get",
                                         data=json.dumps({"p_token": cfg["admin_token"], "p_key": f"forms:{w}"}).encode(),
                                         headers={"apikey": cfg["key"], "Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=20) as r:
                t = r.read()
            cur = json.loads(t) if t else None
            out.update((cur or {}).get("items") or {})
        except Exception as ex:
            log(f"  (Reading forms status from the site failed: {ex})")
    return out


def send_forms_to_printer(forms):
    """שולח כל PDF במייל נפרד למדפסת (HP ePrint מגבילה גודל ומספר קבצים). רק אחרי אישור שלך."""
    import tempfile
    app = outlook_app()
    done = printed_forms()
    tmp = Path(tempfile.mkdtemp())
    for f in forms:
        path = tmp / re.sub(r'[\\/:*?"<>|]', "_", f["pdf"].FileName)
        f["pdf"].SaveAsFile(str(path))
        mail = app.CreateItem(0)
        mail.To = PRINTER_EMAIL
        mail.Subject = f"הדפסה: {f['plan']['site']} {f['device']}"
        mail.Body = " "
        mail.Attachments.Add(str(path))
        mail.Send()
        done[f["item"].EntryID] = {"device": f["device"], "site": f["plan"]["site"], "at": f"{dt.datetime.now():%d/%m/%Y %H:%M}"}
        log(f"  ✓ Sent to printer: {f['plan']['site']} | safe {f['device']}")
    save_printed_forms(done)


def handle_forms(plan_rows, auto):
    """נשלח אוטומטית למדפסת (איגור ביקש, 29/11/2026). משימות השבוע בלי טופס חתום: הודעה."""
    forms, missing, status = find_forms(plan_rows)
    if forms:
        log(f"🖨 {len(forms)} new signed survey forms for this/next week's installations, sending to {PRINTER_EMAIL}:")
        send_forms_to_printer(forms)
        now_s = f"{dt.datetime.now():%d/%m/%Y %H:%M}"
        for k, v in status.items():
            if v["st"] == "new":
                v.update(st="sent", at=now_s)
        upload_forms(status)
        publish_forms_status(status)
        notify(f"לוז התקנות: {len(forms)} טפסי סיור נשלחו להדפסה",
               ", ".join(f"{f['plan']['site']} ({f['device']})" for f in forms[:4]))
    else:
        log("✓ No new signed survey forms to print")
        upload_forms(status)
        publish_forms_status(status)
    if missing:
        log(f"! {len(missing)} installations this/next week have no signed survey form yet:")
        for p in missing:
            log(f"   - {p['date'][8:]}/{p['date'][5:7]} {p['site']} | {p['task']} | safe {p['device'] or '—'}")
        title = f"לוז התקנות: {len(missing)} התקנות השבוע והבא בלי טופס סיור חתום"
        if auto:   # ברקע: התראה בפינה, פעם אחת עד שהרשימה משתנה
            notify(title, ", ".join(f"{p['site']} ({day_label(p['date'])})" for p in missing[:4]) + ("…" if len(missing) > 4 else ""))
        else:      # ב-run.bat: תמיד חלון עם כל הרשימה
            show_box(title, (f"נשלחו עכשיו להדפסה: {len(forms)}\n\n" if forms else "") + "לא נמצא טופס חתום ל:\n" +
                     "\n".join(f"• {day_label(p['date'])}: {p['site']} | {p['task']} | כספת {p['device'] or '—'}" for p in missing))


def heartbeat(ok, kind="", err=""):
    """מצב השרת באתר (server:status): מתי רץ לאחרונה, אם הצליח, ומה הבעיה. רק בהרצה האוטומטית."""
    if "--auto" not in sys.argv:
        return
    try:
        cfg = json.loads(VIEWER_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return
    import socket
    import urllib.request
    now = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    state_path = OUTPUT_DIR / ".server_status.json"
    try:
        last_ok = json.loads(state_path.read_text(encoding="utf-8")).get("last_ok", "")
    except Exception:
        last_ok = ""
    if ok:
        last_ok = now
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        state_path.write_text(json.dumps({"last_ok": last_ok}), encoding="utf-8")
    except Exception:
        pass
    value = {"at": now, "ok": ok, "kind": kind, "err": str(err)[:300], "last_ok": last_ok,
             "host": socket.gethostname(), "os": "windows" if os.name == "nt" else "linux"}
    try:
        req = urllib.request.Request(cfg["supabase_url"].rstrip("/") + "/rest/v1/rpc/lz_flag_set",
                                     data=json.dumps({"p_token": cfg["admin_token"], "p_key": "server:status", "p_value": value},
                                                     ensure_ascii=False).encode(),
                                     headers={"apikey": cfg["key"], "Content-Type": "application/json"})
        urllib.request.urlopen(req, timeout=20).read()
    except Exception as ex:
        log(f"  (Publishing server status failed: {ex})")


def run():
    try:
        main()
        heartbeat(True)
    except SystemExit as ex:
        if isinstance(ex.code, str):    # יציאה עם הודעת שגיאה (למשל לא מחובר למייל)
            heartbeat(False, "login" if "--login" in ex.code else "error", ex.code)
        raise
    except Exception as ex:
        if type(ex).__name__ != "NeedLogin":
            auth = any(k in str(ex) for k in ("AUTHENTICATE failed", "AUTHENTICATIONFAILED", "SMTP sign-in failed"))
            heartbeat(False, "login" if auth else "error", f"{type(ex).__name__}: {ex}")
            raise
        log(f"✗ {ex}")
        heartbeat(False, "login", str(ex))
        notify("לוז התקנות: צריך להיכנס שוב למייל", "הפעל: python3 sync_schedule.py --login")
        sys.exit(2)
    finally:
        if _MAILBOX is not None:
            _MAILBOX.prune_cache()
            _MAILBOX.close()


if __name__ == "__main__":
    run()
