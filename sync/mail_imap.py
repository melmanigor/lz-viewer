# -*- coding: utf-8 -*-
"""
תיבת מייל בלי Outlook (ללינוקס): IMAP לקריאה ו-SMTP לשליחה, עם כניסה של מיקרוסופט (OAuth2).
זו אותה דרך ש-Thunderbird מתחבר בה לחשבון העבודה, לכן לא צריך אישור של IT.

המחלקות כאן מחקות את החלקים של Outlook (win32com) שהסקריפט משתמש בהם:
GetNamespace("MAPI"), GetDefaultFolder, Folders, Items, Restrict, Attachments, SaveAsFile, CreateItem, Send.
כך sync_schedule.py עובד אותו דבר ב-Windows (Outlook) ובלינוקס (IMAP).

כניסה ראשונה (פעם אחת):  python3 sync_schedule.py --login
"""
import base64
import datetime as dt
import email
import email.header
import email.policy
import email.utils
import hashlib
import html
import imaplib
import json
import mimetypes
import os
import re
import smtplib
import ssl
import time
import urllib.error
import urllib.parse
import urllib.request
from email.message import EmailMessage
from pathlib import Path

CLIENT_ID = "9e5f94bc-e8a4-4e73-b8be-63364c29d753"     # Thunderbird (אפליקציה ציבורית של מוזילה)
AUTH_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/"
SCOPES = ("https://outlook.office.com/IMAP.AccessAsUser.All https://outlook.office.com/SMTP.Send "
          "offline_access openid profile email")
IMAP_HOST = os.environ.get("LZ_IMAP_HOST", "outlook.office365.com")
IMAP_PORT = int(os.environ.get("LZ_IMAP_PORT", "993"))
SMTP_HOST = os.environ.get("LZ_SMTP_HOST", "smtp.office365.com")
SMTP_PORT = int(os.environ.get("LZ_SMTP_PORT", "587"))
TEST_PASSWORD = os.environ.get("LZ_MAIL_TEST_PASSWORD")
TEST_CAFILE = os.environ.get("LZ_MAIL_TEST_CAFILE")   # רק לבדיקות מול שרת מקומי. ריק = OAuth2 של מיקרוסופט

NON_MAIL = {"calendar", "contacts", "tasks", "notes", "journal", "outbox", "sync issues", "conversation history",
            "rss feeds", "rss subscriptions", "conflicts", "local failures", "server failures"}   # תיקיות של Exchange בלי מיילים
HEADER_FIELDS = "SUBJECT FROM DATE MESSAGE-ID CONTENT-TYPE X-MS-HAS-ATTACH"
CHUNK = 100


def _tls():
    return ssl.create_default_context(cafile=TEST_CAFILE) if TEST_CAFILE else ssl.create_default_context()


class NeedLogin(Exception):
    pass


# ================================================================ Microsoft login (OAuth2)
def _post(url, fields):
    req = urllib.request.Request(url, data=urllib.parse.urlencode(fields).encode(),
                                 headers={"Content-Type": "application/x-www-form-urlencoded"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as ex:
        try:
            return json.loads(ex.read())
        except Exception:
            return {"error": f"http {ex.code}"}


def _id_claims(id_token):
    try:
        part = id_token.split(".")[1]
        return json.loads(base64.urlsafe_b64decode(part + "=" * (-len(part) % 4)))
    except Exception:
        return {}


class Auth:
    def __init__(self, path):
        self.path = Path(path)

    def load(self):
        try:
            return json.loads(self.path.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def save(self, data):
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
        try:
            os.chmod(tmp, 0o600)
        except Exception:
            pass
        os.replace(tmp, self.path)

    def _store(self, tok, old):
        claims = _id_claims(tok.get("id_token", ""))
        user = (claims.get("preferred_username") or claims.get("email") or old.get("user") or "").strip()
        data = {"user": user,
                "access_token": tok["access_token"],
                "refresh_token": tok.get("refresh_token") or old.get("refresh_token"),
                "expires_at": time.time() + int(tok.get("expires_in", 3600)),
                "updated": f"{dt.datetime.now():%d/%m/%Y %H:%M}"}
        self.save(data)
        return data

    def login(self, say=print):
        """כניסה במכשיר אחר (טלפון/מחשב): מקבלים קוד, נכנסים ל-microsoft.com/devicelogin ומקלידים אותו."""
        r = _post(AUTH_URL + "devicecode", {"client_id": CLIENT_ID, "scope": SCOPES})
        if "device_code" not in r:
            raise RuntimeError(f"Microsoft login failed: {r.get('error')} {r.get('error_description', '')[:300]}")
        say("")
        say("=" * 60)
        say(f"  1. Open on your phone or PC:  {r.get('verification_uri', 'https://microsoft.com/devicelogin')}")
        say(f"  2. Type this code:            {r['user_code']}")
        say("  3. Sign in with your work account and approve.")
        say("=" * 60)
        say("Waiting for you to sign in...")
        interval = int(r.get("interval", 5))
        deadline = time.time() + int(r.get("expires_in", 900))
        while time.time() < deadline:
            time.sleep(interval)
            t = _post(AUTH_URL + "token", {"grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                                           "client_id": CLIENT_ID, "device_code": r["device_code"]})
            if "access_token" in t:
                data = self._store(t, self.load())
                say(f"✓ Signed in as {data['user']}")
                return data
            err = t.get("error")
            if err == "slow_down":
                interval += 5
            elif err != "authorization_pending":
                raise RuntimeError(f"Microsoft login failed: {err} {t.get('error_description', '')[:300]}")
        raise RuntimeError("The code expired before you signed in. Run --login again.")

    def user(self):
        return self.load().get("user", "")

    def token(self):
        """טוקן בתוקף. מתחדש לבד (בלי כניסה מחדש) כל עוד המחשב רץ לפחות פעם ב-90 יום."""
        data = self.load()
        if not data.get("refresh_token"):
            raise NeedLogin("Not signed in to the mailbox. Run: python3 sync_schedule.py --login")
        if data.get("access_token") and data.get("expires_at", 0) - 300 > time.time():
            return data["access_token"]
        t = _post(AUTH_URL + "token", {"grant_type": "refresh_token", "client_id": CLIENT_ID,
                                       "refresh_token": data["refresh_token"], "scope": SCOPES})
        if "access_token" not in t:
            why = (t.get("error_description") or "").split("\r")[0].split("\n")[0][:300]
            raise NeedLogin(f"Mailbox sign-in expired ({t.get('error')}; signed in {data.get('updated', '?')}; {why}). "
                            "Run: python3 sync_schedule.py --login")
        return self._store(t, data)["access_token"]


def _xoauth2(user, token):
    return f"user={user}\x01auth=Bearer {token}\x01\x01"


# ================================================================ helpers
def _dec(value):
    """כותרת מייל (גם בקידוד =?utf-8?B?...?=) לטקסט רגיל."""
    if not value:
        return ""
    try:
        return str(email.header.make_header(email.header.decode_header(value)))
    except Exception:
        return str(value)


def _local(d):
    """תאריך עם אזור זמן -> שעון מקומי בלי אזור זמן (כמו ReceivedTime של Outlook)."""
    if d.tzinfo is not None:
        d = d.astimezone().replace(tzinfo=None)
    return d.replace(second=0, microsecond=0)


def _imap_date(d):
    return f"{d.day:02d}-{('Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec')[d.month - 1]}-{d.year}"


def _utf7_decode(s):
    """שם תיקייה ב-IMAP (UTF-7 מותאם) לטקסט רגיל, רק לתצוגה."""
    def rep(m):
        b = m.group(1)
        if not b:
            return "&"
        b = b.replace(",", "/")
        try:
            return base64.b64decode(b + "=" * (-len(b) % 4)).decode("utf-16-be")
        except Exception:
            return m.group(0)
    return re.sub(r"&([^-]*)-", rep, s)


def _quote(name):
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _fetch_records(data):
    """תשובת FETCH של imaplib -> רשימת (מטא-נתונים, תוכן)."""
    out, cur = [], None
    for part in data or []:
        if isinstance(part, tuple):
            if cur:
                out.append(cur)
            cur = [part[0], part[1]]
        elif isinstance(part, bytes) and cur is not None:
            cur[0] += b" " + part
    if cur:
        out.append(cur)
    return out


# ================================================================ Outlook-like objects
class Attachment:
    def __init__(self, part):
        self._part = part
        self.FileName = part.get_filename() or ""
        self.ContentId = str(part.get("Content-ID") or "").strip().strip("<>")   # תמונה בתוך גוף המייל: <img src="cid:...">

    def SaveAsFile(self, path):
        data = self._part.get_payload(decode=True) or b""
        Path(path).write_bytes(data)


class Attachments:
    def __init__(self, items):
        self._items = list(items)
        self.Count = len(self._items)

    def Item(self, i):
        return self._items[i - 1]

    def __iter__(self):
        return iter(self._items)

    def Add(self, path):
        self._items.append(str(path))
        self.Count = len(self._items)


class ExchangeSender:
    def GetExchangeUser(self):
        return None


class Mail:
    """מייל אחד מהתיבה. הכותרות נטענות מראש, הגוף והקבצים רק כשצריך (ונשמרים במטמון בדיסק)."""
    Class = 43

    def __init__(self, box, folder, uid, meta, header_bytes):
        self._box, self._folder, self._uid = box, folder, uid
        h = email.message_from_bytes(header_bytes or b"")
        self.Subject = _dec(h.get("Subject"))
        name, addr = email.utils.parseaddr(_dec(h.get("From")))
        self.SenderName = name or addr
        self.SenderEmailAddress = addr
        self.Sender = ExchangeSender()
        m = re.search(rb'INTERNALDATE "([^"]+)"', meta)
        received = None
        if m:
            try:
                received = _local(dt.datetime.strptime(m.group(1).decode(), "%d-%b-%Y %H:%M:%S %z"))
            except Exception:
                received = None
        sent = None
        try:
            sent = _local(email.utils.parsedate_to_datetime(h.get("Date")))
        except Exception:
            pass
        self.ReceivedTime = received or sent or dt.datetime(1970, 1, 1)
        self.SentOn = sent or self.ReceivedTime
        mid = (h.get("Message-ID") or "").strip()
        self.EntryID = mid or f"{folder.EntryID}:{uid}"
        ctype = (h.get("Content-Type") or "").lower()
        has = h.get("X-MS-Has-Attach")
        self._maybe_att = (has.strip().lower() == "yes") if has is not None else ctype.startswith("multipart/") and "alternative" not in ctype.split(";")[0]
        self._msg = None
        self._atts = None

    def _full(self):
        if self._msg is None:
            raw = self._box.fetch_raw(self._folder, self._uid)
            self._msg = email.message_from_bytes(raw, policy=email.policy.default)
        return self._msg

    def _part_text(self, kind):
        msg = self._full()
        try:
            part = msg.get_body(preferencelist=(kind,))
        except Exception:
            part = None
        if part is None or part.get_content_subtype() != kind:
            return None
        try:
            return part.get_content()
        except Exception:
            payload = part.get_payload(decode=True) or b""
            for cs in (part.get_content_charset(), "utf-8", "windows-1255"):
                try:
                    return payload.decode(cs or "utf-8")
                except Exception:
                    continue
            return payload.decode("utf-8", "replace")

    @property
    def HTMLBody(self):
        t = self._part_text("html")
        if t is not None:
            return t
        plain = self._part_text("plain") or ""
        return "<html><body><pre>" + html.escape(plain) + "</pre></body></html>" if plain else ""

    @property
    def Body(self):
        t = self._part_text("plain")
        if t is not None:
            return t
        h = self._part_text("html") or ""
        h = re.sub(r"(?is)<(style|script)[^>]*>.*?</\1>", " ", h)
        h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>", "\n", h)
        return html.unescape(re.sub(r"<[^>]+>", "", h))

    @property
    def Attachments(self):
        if self._atts is None:
            if not self._maybe_att:
                self._atts = Attachments([])
            else:
                parts = [p for p in self._full().walk() if not p.is_multipart() and p.get_filename()]
                self._atts = Attachments(Attachment(p) for p in parts)
        return self._atts

    @property
    def InlineImages(self):
        """כל התמונות במייל, גם כשהשרת מסמן שאין קבצים מצורפים (תמונות שהודבקו בגוף המייל) וגם בלי שם קובץ."""
        out = []
        for p in self._full().walk():
            if p.get_content_maintype() == "image":
                a = Attachment(p)
                a.FileName = a.FileName or f"image.{p.get_content_subtype()}"
                out.append(a)
        return Attachments(out)


class Items:
    """המיילים בתיקייה, מהחדש לישן. ברירת מחדל: רק מהימים האחרונים (lookback_days)."""

    def __init__(self, folder):
        self._folder = folder
        self._since = dt.datetime.now() - dt.timedelta(days=folder._box.lookback_days)
        self._subject = None
        self._uids = None

    def _resolve(self):
        if self._uids is None:
            self._uids = self._folder._box.search(self._folder, self._since, self._subject)
        return self

    def Sort(self, *_a, **_k):
        self._resolve()      # מהחדש לישן תמיד

    def Restrict(self, flt):
        """שני הסוגים שהסקריפט משתמש בהם: [ReceivedTime] >= 'MM/DD/YYYY ...' ונושא LIKE '%מילה%'."""
        n = Items(self._folder)
        m = re.search(r"\[ReceivedTime\]\s*>=\s*'(\d{1,2})/(\d{1,2})/(\d{4})", flt)
        if m:
            n._since = dt.datetime(int(m.group(3)), int(m.group(1)), int(m.group(2)))
        m = re.search(r"subject\"?\s+LIKE\s+'%(.+?)%'", flt, re.I)
        if m:
            n._subject = m.group(1)
            if not re.search(r"\[ReceivedTime\]", flt):   # לפי נושא: עד subject_days אחורה (טפסי סיור)
                days = self._folder._box.subject_days
                n._since = dt.datetime.now() - dt.timedelta(days=days) if days else None
        return n._resolve()

    def __iter__(self):
        self._resolve()
        mails = []
        box = self._folder._box
        for i in range(0, len(self._uids), CHUNK):
            try:
                mails.extend(box.fetch_headers(self._folder, self._uids[i:i + CHUNK]))
            except Exception as ex:
                box.log(f"  (Reading {self._folder.Name} failed: {ex})")
                break
        if self._subject:
            mails = [x for x in mails if self._subject in x.Subject]
        if self._since:
            mails = [x for x in mails if x.ReceivedTime >= self._since.replace(hour=0, minute=0)]
        mails.sort(key=lambda x: x.ReceivedTime, reverse=True)
        return iter(mails)


class Folder:
    def __init__(self, box, name, delim, flags):
        self._box, self.EntryID, self._delim, self._flags = box, name, delim, flags
        self.Name = _utf7_decode(name.rsplit(delim, 1)[-1] if delim else name)

    @property
    def Folders(self):
        return self._box.children(self)

    @property
    def Parent(self):
        return self._box.parent(self)

    @property
    def Items(self):
        return Items(self)


class Root:
    def __init__(self, box):
        self._box, self.EntryID, self.Name = box, "", ""

    @property
    def Folders(self):
        return self._box.children(None)


class Namespace:
    # מספרי התיקיות של Outlook -> סימון IMAP / שם ב-Exchange
    DEFAULTS = {6: ("\\Inbox", "INBOX"), 5: ("\\Sent", "Sent Items"), 16: ("\\Drafts", "Drafts"),
                3: ("\\Trash", "Deleted Items"), 4: (None, "Outbox"), 23: ("\\Junk", "Junk Email")}

    def __init__(self, box):
        self._box = box

    def GetDefaultFolder(self, n):
        flag, name = self.DEFAULTS[n]
        f = self._box.find(flag, name)
        if not f:
            raise LookupError(f"No folder {name}")
        return f

    @property
    def Folders(self):
        return self._box.children(None)


class OutMail:
    """מייל חדש: Send() שולח ב-SMTP, Save() שומר בטיוטות (אפשר לשלוח אחר כך מ-Outlook בטלפון או באתר)."""

    def __init__(self, box):
        self._box = box
        self.To = self.CC = self.Subject = self.Body = self.HTMLBody = ""
        self.Attachments = Attachments([])

    def _build(self):
        msg = EmailMessage()
        msg["From"] = self._box.user
        msg["To"] = ", ".join(a.strip() for a in re.split(r"[;,]", self.To) if a.strip())
        if self.CC:
            msg["Cc"] = ", ".join(a.strip() for a in re.split(r"[;,]", self.CC) if a.strip())
        msg["Subject"] = self.Subject
        msg["Date"] = email.utils.formatdate(localtime=True)
        msg["Message-ID"] = email.utils.make_msgid()
        reply_to = getattr(self, "InReplyTo", "")   # תשובה באותו שרשור
        if reply_to:
            msg["In-Reply-To"] = reply_to
            msg["References"] = reply_to
        msg.set_content(self.Body or " ")
        if self.HTMLBody:
            msg.add_alternative(self.HTMLBody, subtype="html")
        for path in self.Attachments:
            p = Path(path)
            ctype = mimetypes.guess_type(p.name)[0] or "application/octet-stream"
            main, sub = ctype.split("/", 1)
            msg.add_attachment(p.read_bytes(), maintype=main, subtype=sub, filename=p.name)
        return msg

    def Display(self):
        pass

    def Send(self):
        self._box.smtp_send(self._build())

    def Save(self):
        self._box.save_draft(self._build())


class Mailbox:
    """החיבור לתיבה: אחד לכל הרצה."""

    def __init__(self, token_path, cache_dir, lookback_days=11, log=print, subject_days=None):
        self.auth = Auth(token_path)
        self.cache = Path(cache_dir)
        self.lookback_days = lookback_days
        self.subject_days = subject_days
        self.log = log
        self._imap = None
        self._selected = None
        self._folders = None
        self._uidv = {}
        self._uidnext = {}
        self._searches = None
        self.user = os.environ.get("LZ_MAIL_USER") or self.auth.user()

    # ---- Outlook-like entry points
    def GetNamespace(self, _name="MAPI"):
        return Namespace(self)

    def CreateItem(self, _kind=0):
        return OutMail(self)

    # ---- IMAP
    def _connect(self):
        if self._imap is not None:
            return self._imap
        c = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, ssl_context=_tls(), timeout=60)
        if TEST_PASSWORD:
            c.login(self.user, TEST_PASSWORD)
        else:
            tok = self.auth.token()
            self.user = self.auth.user() or self.user
            c.authenticate("XOAUTH2", lambda _x: _xoauth2(self.user, tok).encode())
        self._imap, self._selected = c, None
        return c

    def _run(self, fn):
        """פקודת IMAP. אם החיבור נפל באמצע (הרצה ארוכה), מתחברים שוב פעם אחת."""
        try:
            return fn(self._connect())
        except (imaplib.IMAP4.abort, OSError):
            self._imap = None
            return fn(self._connect())

    def _select(self, c, folder):
        if self._selected != folder.EntryID:
            typ, _ = c.select(_quote(folder.EntryID), readonly=True)
            if typ != "OK":
                raise RuntimeError(f"cannot open folder {folder.Name}")
            self._selected = folder.EntryID
            uv = c.response("UIDVALIDITY")[1]
            self._uidv[folder.EntryID] = (uv[0] or b"").decode() if uv and uv[0] else ""
            un = c.response("UIDNEXT")[1]
            try:
                self._uidnext[folder.EntryID] = int(un[0]) if un and un[0] else 0
            except ValueError:
                self._uidnext[folder.EntryID] = 0

    def folders(self):
        if self._folders is None:
            typ, data = self._run(lambda c: c.list())
            out = []
            for line in data or []:
                if isinstance(line, tuple):
                    line = line[0] + b'"' + line[1] + b'"'
                m = re.match(rb'\((?P<f>[^)]*)\) (?P<d>"(?:[^"\\]|\\.)*"|NIL) (?P<n>.+)$', line or b"")
                if not m:
                    continue
                flags = m.group("f").decode(errors="replace")
                d = m.group("d").decode()
                delim = "" if d == "NIL" else d[1:-1].replace("\\\\", "\\")
                n = m.group("n").decode("utf-8", "replace").strip()
                if n.startswith('"'):
                    n = n[1:-1].replace('\\"', '"').replace("\\\\", "\\")
                if "\\noselect" in flags.lower() and "\\haschildren" not in flags.lower():
                    continue
                out.append(Folder(self, n, delim, flags))
            self._folders = out
        return self._folders

    def find(self, flag, name):
        fs = self.folders()
        if flag:
            for f in fs:
                if flag.lower() in f._flags.lower().split():
                    return f
        for f in fs:
            if f.EntryID.lower() == name.lower():
                return f
        return None

    def children(self, parent):
        out = []
        for f in self.folders():
            if not f._delim or f._delim not in f.EntryID:
                up = None
            else:
                up = f.EntryID.rsplit(f._delim, 1)[0]
            if parent is None and up is None:
                out.append(f)
            elif parent is not None and up is not None and up.lower() == parent.EntryID.lower():
                out.append(f)
        return out

    def parent(self, folder):
        if folder._delim and folder._delim in folder.EntryID:
            up = folder.EntryID.rsplit(folder._delim, 1)[0]
            for f in self.folders():
                if f.EntryID.lower() == up.lower():
                    return f
        return Root(self)

    def _search_cache(self):
        if self._searches is None:
            try:
                self._searches = json.loads((self.cache / "searches.json").read_text(encoding="utf-8"))
            except Exception:
                self._searches = {}
        return self._searches

    def search(self, folder, since, subject):
        """חיפוש לפי נושא (טפסי סיור) נשמר בין הרצות: בפעם הבאה בודקים רק מיילים שהגיעו מאז."""
        if folder.EntryID.split(folder._delim or "/")[0].lower() in NON_MAIL:
            return []
        if not subject:
            return self._search(folder, since, subject, 0)
        key = f"{self.user}|{folder.EntryID}|{subject}"
        cache = self._search_cache()
        old = cache.get(key) or {}
        self._run(lambda c: self._select(c, folder))
        uv, top = self._uidv.get(folder.EntryID, ""), self._uidnext.get(folder.EntryID, 0) - 1
        start = old.get("top", 0) + 1 if old.get("uv") == uv and old.get("top") else 0
        if start and top and start > top:
            new = []
        else:
            new = [u for u in self._search(folder, since, subject, start) if u >= start]
        uids = sorted(set(new) | set(old.get("uids", []) if start else []), reverse=True)
        if top > 0:
            cache[key] = {"uv": uv, "top": max(top, max(uids) if uids else 0), "uids": uids}
            try:
                self.cache.mkdir(parents=True, exist_ok=True)
                (self.cache / "searches.json").write_text(json.dumps(cache), encoding="utf-8")
            except Exception:
                pass
        return uids

    def _search(self, folder, since, subject, start):
        def go(c):
            self._select(c, folder)
            crit = ["SINCE", _imap_date(since - dt.timedelta(days=1))] if since else []
            if start:
                crit += ["UID", f"{start}:*"]
            if subject:
                try:      # חיפוש לפי נושא בעברית בצד השרת (מהיר). אם השרת לא תומך: מסננים אצלנו
                    c.literal = subject.encode("utf-8")
                    typ, data = c.uid("SEARCH", "CHARSET", "UTF-8", *crit, "SUBJECT")
                    if typ == "OK":
                        return data
                except imaplib.IMAP4.error:
                    pass
                finally:
                    c.literal = None
            if not crit:    # בלי חיפוש בעברית בשרת: לא עוברים על כל התיבה, רק על השנה האחרונה
                crit = ["SINCE", _imap_date(dt.datetime.now() - dt.timedelta(days=400))]
            typ, data = c.uid("SEARCH", *crit)
            if typ != "OK":
                raise RuntimeError(f"search failed in {folder.Name}")
            return data
        t0 = time.time()
        data = self._run(go)
        uids = [int(x) for x in b" ".join(d for d in data if d).split()]
        if len(uids) > 300 or time.time() - t0 > 10:
            self.log(f"  ({folder.Name}: {len(uids)} emails to check{', subject ' + subject if subject else ''}, {time.time() - t0:.0f}s)")
        return sorted(uids, reverse=True)

    def fetch_headers(self, folder, uids):
        def go(c):
            self._select(c, folder)
            typ, data = c.uid("FETCH", ",".join(str(u) for u in uids),
                              f"(UID INTERNALDATE BODY.PEEK[HEADER.FIELDS ({HEADER_FIELDS})])")
            return data
        out = []
        for meta, hdr in _fetch_records(self._run(go)):
            m = re.search(rb"UID (\d+)", meta)
            if m:
                out.append(Mail(self, folder, int(m.group(1)), meta, hdr))
        return out

    def fetch_raw(self, folder, uid):
        self.cache.mkdir(parents=True, exist_ok=True)
        self._run(lambda c: self._select(c, folder))
        key = hashlib.sha1(f"{self.user}|{folder.EntryID}|{self._uidv.get(folder.EntryID, '')}|{uid}".encode()).hexdigest()
        p = self.cache / f"{key}.eml"
        if p.exists():
            return p.read_bytes()

        def go(c):
            self._select(c, folder)
            typ, data = c.uid("FETCH", str(uid), "(BODY.PEEK[])")
            recs = _fetch_records(data)
            if typ != "OK" or not recs:
                raise RuntimeError("message not found")
            return recs[0][1]
        raw = self._run(go)
        p.write_bytes(raw)
        return raw

    def prune_cache(self, days=300):
        try:
            old = time.time() - days * 86400
            for p in self.cache.glob("*.eml"):
                if p.stat().st_mtime < old:
                    p.unlink()
        except Exception:
            pass

    def save_draft(self, msg):
        drafts = self.find("\\Drafts", "Drafts")
        if not drafts:
            raise RuntimeError("No Drafts folder")
        data = msg.as_bytes(policy=email.policy.SMTP)
        typ, resp = self._run(lambda c: c.append(_quote(drafts.EntryID), "(\\Draft)", imaplib.Time2Internaldate(time.time()), data))
        if typ != "OK":
            raise RuntimeError(f"saving draft failed: {resp}")

    # ---- SMTP
    def smtp_send(self, msg):
        s = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=60)
        try:
            s.ehlo()
            if s.has_extn("starttls"):
                s.starttls(context=_tls())
                s.ehlo()
            if TEST_PASSWORD:
                if s.has_extn("auth"):
                    s.login(self.user, TEST_PASSWORD)
            else:
                tok = self.auth.token()
                code, resp = s.docmd("AUTH", "XOAUTH2 " + base64.b64encode(_xoauth2(self.auth.user() or self.user, tok).encode()).decode())
                if code != 235:
                    raise RuntimeError(f"SMTP sign-in failed: {code} {resp[:200]!r}")
            s.send_message(msg)
        finally:
            try:
                s.quit()
            except Exception:
                pass

    def close(self):
        try:
            if self._imap is not None:
                self._imap.logout()
        except Exception:
            pass
        self._imap = None
