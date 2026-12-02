"""Copy mails from chosen senders to a second IMAP mailbox, verify, then delete.

Commands (run them in this order):
    python mailmover.py test     Log in to both mailboxes and list their folders.
    python mailmover.py top      Report which senders/domains take the most space. Read-only.
    python mailmover.py list     Dry run: show what would be copied. Changes nothing.
    python mailmover.py copy     Copy matching mails to the target mailbox.
    python mailmover.py verify   Check every matching mail exists on the target.
    python mailmover.py sync     copy + verify + delete (asks YES) for all senders in config.ini.
                                 Use it now and then to move newly arrived mails.
    python mailmover.py save-passwords
                                 Save both passwords in Windows Credential Manager
                                 (needed for automatic runs; pip install keyring first).
    python mailmover.py organize Move mails on the target into one folder per sender-list entry.
    python mailmover.py dedupe   Remove exact duplicate copies on the target mailbox (asks YES).
    python mailmover.py delete   Delete originals that are verified on the target.
                                 Asks you to type YES first.

Options:
    --sender ADDRESS   Only handle this sender (overrides config.ini; repeatable).
    --config FILE      Use another config file (default: config.ini next to this script).

Passwords are asked with getpass and never written anywhere.
Every run writes a CSV log in the logs/ folder.
"""

from __future__ import annotations

import argparse
import configparser
import csv
import datetime as dt
import getpass
import imaplib
import re
import sys
from dataclasses import dataclass
from email import message_from_bytes, policy
from email.utils import getaddresses
from pathlib import Path

HERE = Path(__file__).resolve().parent
BATCH = 200  # UIDs per FETCH command


# --------------------------------------------------------------------------- config

@dataclass
class Account:
    name: str
    host: str
    port: int
    user: str
    folder: str


FOLDER_NAMES: dict[str, str] = {}  # sender-list entry -> folder name on the target
OWN_ADDRESS = ""                   # the source mailbox address (mails sent by you)
SENT_SUBFOLDER = False             # True: your sent mails go to <folder>/Sent instead of <folder>


def load_config(path: Path):
    if not path.exists():
        sys.exit(f"Config file not found: {path}\nCopy config.example.ini to config.ini and fill it in.")
    cp = configparser.ConfigParser()
    cp.read(path, encoding="utf-8")
    accounts = {}
    for name in ("source", "target"):
        s = cp[name]
        accounts[name] = Account(name, s.get("host"), s.getint("port", 993), s.get("user"), s.get("folder", "INBOX"))
    senders = []
    for line in cp.get("senders", "addresses", fallback="").splitlines():
        entry, _, folder = line.partition("=")
        entry = entry.strip().lower()
        if entry:
            senders.append(entry)
            FOLDER_NAMES[entry] = folder.strip() or entry
    global OWN_ADDRESS, SENT_SUBFOLDER
    OWN_ADDRESS = accounts["source"].user.lower()
    SENT_SUBFOLDER = cp.getboolean("target", "sent_subfolder", fallback=False)
    return accounts["source"], accounts["target"], senders


# --------------------------------------------------------------------------- imap helpers

_PASSWORDS: dict[str, str] = {}  # kept in memory only, for reconnecting during this run


KEYRING_SERVICE = "telenet-mailmover"
UNATTENDED = False  # set by --yes: never prompt, never wait for input


def stored_password(user: str):
    """Password saved in Windows Credential Manager by 'save-passwords', or None."""
    try:
        import keyring
        return keyring.get_password(KEYRING_SERVICE, user)
    except Exception:
        return None


def ask_password(acc: Account) -> str:
    print(f"Password for {acc.user} ({acc.name}):")
    print("  Copy it in Proton Pass, then just press Enter here to read it from the clipboard,")
    pw = getpass.getpass("  or type/paste it (invisible) and press Enter: ")
    return pw or read_clipboard()


def connect(acc: Account) -> imaplib.IMAP4_SSL:
    if acc.user in _PASSWORDS:
        return _open(acc, _PASSWORDS[acc.user])
    pw = stored_password(acc.user)
    if pw:
        print(f"Using the saved password for {acc.user} from Windows Credential Manager.")
    elif UNATTENDED:
        sys.exit(f"No saved password for {acc.user}. Run: python mailmover.py save-passwords")
    else:
        pw = ask_password(acc)
    return _login(acc, pw)


def _login(acc: Account, pw: str) -> imaplib.IMAP4_SSL:
    bad = [c for c in pw if ord(c) < 32]
    pw = "".join(c for c in pw if ord(c) >= 32).strip()
    print(f"  Received a password of {len(pw)} characters.")
    if bad:
        print(f"  Note: removed {len(bad)} control character(s); the paste did not arrive cleanly.")
    conn = _open(acc, pw)
    _PASSWORDS[acc.user] = pw
    return conn


_IP_CACHE: dict[tuple, str] = {}  # host lookups that worked once are reused (Windows DNS hiccups)


class CachedIMAP(imaplib.IMAP4_SSL):
    """IMAP4_SSL that connects to a remembered IP but still checks the certificate for the host name."""

    def _create_socket(self, timeout):
        import socket
        key = (self.host, self.port)
        if key not in _IP_CACHE:
            _IP_CACHE[key] = socket.getaddrinfo(self.host, self.port, type=socket.SOCK_STREAM)[0][4][0]
        sock = socket.create_connection((_IP_CACHE[key], self.port), timeout)
        return self.ssl_context.wrap_socket(sock, server_hostname=self.host)


def _open(acc: Account, pw: str) -> imaplib.IMAP4_SSL:
    import time
    waits = [5, 15, 30, 60]
    for attempt in range(len(waits) + 1):
        try:
            conn = CachedIMAP(acc.host, acc.port, timeout=60)
            break
        except OSError as e:
            if attempt == len(waits):
                sys.exit(f"Cannot reach {acc.host}:{acc.port} after {attempt + 1} tries: {e}")
            print(f"  Cannot reach {acc.host} ({e}); retrying in {waits[attempt]} seconds...")
            time.sleep(waits[attempt])
    try:
        conn.login(acc.user, pw)
    except imaplib.IMAP4.error as e:
        sys.exit(f"Login failed for {acc.user}. Server said: {e}")
    print(f"  {acc.user}: login OK.")
    return conn


def read_clipboard() -> str:
    """Read text from the clipboard using tkinter (part of standard Python on Windows)."""
    try:
        import tkinter
        root = tkinter.Tk()
        root.withdraw()
        text = root.clipboard_get()
        root.destroy()
        print("  Read the password from the clipboard.")
        return text
    except Exception as e:
        sys.exit(f"Could not read the clipboard: {e}")


def quote(folder: str) -> str:
    return '"' + folder.replace("\\", "\\\\").replace('"', '\\"') + '"'


def select(conn, folder: str, readonly: bool):
    typ, data = conn.select(quote(folder), readonly=readonly)
    if typ != "OK":
        sys.exit(f"Cannot open folder {folder!r}: {data}")


def ensure_folder(conn, folder: str):
    if folder.upper() == "INBOX":
        return
    if "/" in folder:  # create the parent first (BOL.com before BOL.com/Sent)
        ensure_folder(conn, folder.rsplit("/", 1)[0])
    typ, _ = conn.select(quote(folder), readonly=True)
    if typ != "OK":
        typ, data = conn.create(quote(folder))
        if typ != "OK":
            sys.exit(f"Cannot create folder {folder!r}: {data}")
        print(f"Created folder {folder!r} on target.")


def uid_search(conn, *criteria) -> list[bytes]:
    typ, data = conn.uid("SEARCH", None, *criteria)
    if typ != "OK":
        raise RuntimeError(f"SEARCH failed: {data}")
    return data[0].split() if data and data[0] else []


def chunks(seq, n):
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


@dataclass
class Mail:
    folder: str
    uid: bytes
    sender: str
    message_id: str
    date: str
    subject: str
    size: int
    recipients: tuple = ()


def fetch_headers(conn, folder: str, uids: list[bytes]) -> list[Mail]:
    """Fetch From/Message-ID/Date/Subject and size for the given UIDs."""
    out = []
    for part in chunks(uids, BATCH):
        typ, data = conn.uid("FETCH", b",".join(part),
                             "(RFC822.SIZE BODY.PEEK[HEADER.FIELDS (FROM TO CC BCC MESSAGE-ID DATE SUBJECT)])")
        if typ != "OK":
            raise RuntimeError(f"FETCH failed: {data}")
        for item in data:
            if not isinstance(item, tuple):
                continue
            meta, raw = item
            uid = re.search(rb"UID (\d+)", meta).group(1)
            size = int(re.search(rb"RFC822\.SIZE (\d+)", meta).group(1))
            msg = message_from_bytes(raw, policy=policy.compat32)
            addrs = [a.lower() for _, a in getaddresses(msg.get_all("From", []))]
            rcpt = tuple(a.lower() for _, a in getaddresses(
                msg.get_all("To", []) + msg.get_all("Cc", []) + msg.get_all("Bcc", [])) if a)
            out.append(Mail(folder, uid, addrs[0] if addrs else "", (msg.get("Message-ID") or "").strip(),
                            str(msg.get("Date", "")), decode(msg.get("Subject", "")), size, rcpt))
    return out


def decode(value: str) -> str:
    from email.header import decode_header, make_header
    try:
        return str(make_header(decode_header(value)))
    except Exception:
        return str(value)


def sender_matches(address: str, wanted: str) -> bool:
    """'name@bol.com' matches exactly; 'bol.com' or '@bol.com' matches the domain and its subdomains."""
    wanted = wanted.lstrip("@") if wanted.startswith("@") else wanted
    if "@" in wanted:
        return address == wanted
    domain = address.rpartition("@")[2]
    return domain == wanted or domain.endswith("." + wanted)


SKIP_FLAGS = {b"\\noselect", b"\\trash", b"\\junk", b"\\drafts"}
SKIP_NAMES = {"trash", "junk", "drafts", "spam"}


def all_folders(conn) -> list[str]:
    """Every selectable folder except Trash, Junk and Drafts."""
    typ, data = conn.list()
    out = []
    for line in data or []:
        if not line:
            continue
        m = re.match(rb'\((?P<flags>[^)]*)\) (?:"[^"]*"|NIL) (?P<name>.+)$', line)
        if not m:
            continue
        flags = {f.lower() for f in m.group("flags").split()}
        name = m.group("name").decode()
        if name.startswith('"') and name.endswith('"'):
            name = name[1:-1].replace('\\"', '"').replace("\\\\", "\\")
        if flags & SKIP_FLAGS or name.lower() in SKIP_NAMES:
            continue
        out.append(name)
    return out


def source_folders(conn, src: Account) -> list[str]:
    return all_folders(conn) if src.folder.strip() == "*" else [src.folder]


def matched_entry(m: Mail, senders: list[str]):
    """The sender-list entry this mail belongs to (from it, or sent by you to it)."""
    for x in senders:
        if sender_matches(m.sender, x):
            return x
    if m.sender == OWN_ADDRESS:
        for x in senders:
            if any(sender_matches(r, x) for r in m.recipients):
                return x
    return None


def target_folder(tgt: Account, m: Mail, senders: list[str]) -> str:
    """GROUP: one folder per sender-list entry; your sent mails go in the same folder
    (or in <folder>/Sent when sent_subfolder = yes).
    SAME: same folder name as on the source. Anything else: that one fixed folder."""
    mode = tgt.folder.strip().upper()
    if mode == "GROUP":
        entry = matched_entry(m, senders)
        if entry:
            name = FOLDER_NAMES.get(entry, entry)
            return f"{name}/Sent" if (SENT_SUBFOLDER and m.sender == OWN_ADDRESS) else name
        return m.folder
    return m.folder if mode == "SAME" else tgt.folder


def matching_mails(conn, src: Account, senders: list[str]) -> list[Mail]:
    """Server-side search by FROM, then an exact address/domain check on our side."""
    found: dict[tuple, Mail] = {}
    for folder in source_folders(conn, src):
        select(conn, folder, readonly=True)
        for s in senders:
            term = quote(s.lstrip("@"))
            # mails FROM the sender
            uids = uid_search(conn, "FROM", term)
            # and mails YOU sent TO / CC / BCC the sender, so both sides of the conversation move
            uids += uid_search(conn, "FROM", quote(src.user), "OR", "OR", "TO", term, "CC", term, "BCC", term)
            for m in fetch_headers(conn, folder, sorted(set(uids), key=int)):
                # IMAP search is a loose substring match; check exactly on our side
                if sender_matches(m.sender, s) or (
                        m.sender == src.user.lower() and any(sender_matches(r, s) for r in m.recipients)):
                    found[(folder, m.uid)] = m
    return sorted(found.values(), key=lambda m: (m.folder, int(m.uid)))


def fingerprint(m: Mail) -> tuple:
    """Identity of a mail when its Message-ID can't be used: sender + exact Date header + subject."""
    return (m.sender, " ".join(m.date.split()), " ".join(m.subject.split()))


def _imap_date(d: dt.date) -> str:
    return f"{d.day}-{['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][d.month - 1]}-{d.year}"


def target_has(conn, m: Mail, folder: str = "") -> bool:
    """Is this mail already in the selected target folder?
    First by Message-ID; if that finds nothing (missing or oddly formatted ID),
    by sender + Date header + subject among mails sent around the same day."""
    if m.message_id and uid_search(conn, "HEADER", "Message-ID", quote(m.message_id)):
        return True
    from email.utils import parsedate_to_datetime
    try:
        day = parsedate_to_datetime(m.date).date()
    except Exception:
        return False
    crit = ["SENTSINCE", _imap_date(day - dt.timedelta(days=1)),
            "SENTBEFORE", _imap_date(day + dt.timedelta(days=2))]
    if m.sender:
        crit = ["FROM", quote(m.sender)] + crit
    uids = uid_search(conn, *crit)
    return any(fingerprint(c) == fingerprint(m) for c in fetch_headers(conn, folder, uids))


# --------------------------------------------------------------------------- logging

def open_log(command: str):
    (HERE / "logs").mkdir(exist_ok=True)
    path = HERE / "logs" / f"{dt.datetime.now():%Y%m%d-%H%M%S}-{command}.csv"
    f = open(path, "w", newline="", encoding="utf-8-sig")  # utf-8-sig opens cleanly in Excel
    w = csv.writer(f, delimiter=";")
    w.writerow(["result", "folder", "uid", "sender", "recipients", "date", "subject", "size_bytes", "message_id"])
    return f, w, path


def log(w, result, m: Mail):
    w.writerow([result, m.folder, m.uid.decode(), m.sender, ", ".join(m.recipients), m.date, m.subject, m.size, m.message_id])


def human(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


# --------------------------------------------------------------------------- commands

def cmd_test(src, tgt, senders):
    for acc in (src, tgt):
        conn = connect(acc)
        typ, folders = conn.list()
        print(f"\n{acc.user}: login OK. Folders:")
        for f in folders:
            print("   ", f.decode(errors="replace"))
        conn.logout()


def cmd_list(src, tgt, senders):
    conn = connect(src)
    mails = matching_mails(conn, src, senders)
    conn.logout()
    f, w, path = open_log("list")
    by_sender, by_folder = {}, {}
    for m in mails:
        log(w, "would-copy", m)
        entry = next((x for x in senders if sender_matches(m.sender, x)), None)
        if entry is None:
            entry = next((f"{x} (sent by you)" for x in senders
                          if any(sender_matches(r, x) for r in m.recipients)), m.sender)
        for d, k in ((by_sender, entry), (by_folder, m.folder)):
            c, sz = d.get(k, (0, 0))
            d[k] = (c + 1, sz + m.size)
    f.close()
    where = "all folders (except Trash, Junk, Drafts)" if src.folder.strip() == "*" else src.folder
    print(f"\nDry run on {src.user}, {where}. Nothing was changed.")
    print(f"Looking for: {', '.join(senders)}")
    print(f"\nTotal: {len(mails)} mails, {human(sum(m.size for m in mails))}")
    print("\nBy entry in your sender list:")
    for k, (c, sz) in sorted(by_sender.items(), key=lambda x: -x[1][0]):
        print(f"  {k:45} {c:6} mails  {human(sz):>10}")
    print("\nBy folder:")
    for k, (c, sz) in sorted(by_folder.items()):
        print(f"  {k:45} {c:6} mails  {human(sz):>10}")
    no_id = sum(1 for m in mails if not m.message_id)
    if no_id:
        print(f"\nNote: {no_id} mails have no Message-ID; they are matched by sender + date + subject instead.")
    print(f"\nEvery mail is listed in: {path}")


DROPPED = (imaplib.IMAP4.abort, OSError)  # connection lost or reset by the server


def copy_one(s, t, m: Mail, tf: str) -> str:
    """Copy one mail. Returns the log result. Raises DROPPED errors to the caller."""
    ensure_folder(t, tf)
    select(t, tf, readonly=True)  # (re)select so newly added mails are searchable
    if target_has(t, m, tf):
        return "already-on-target"
    select(s, m.folder, readonly=True)
    typ, data = s.uid("FETCH", m.uid, "(FLAGS INTERNALDATE BODY.PEEK[])")
    raw = next((d[1] for d in data if isinstance(d, tuple)), None)
    meta = next((d[0] for d in data if isinstance(d, tuple)), b"")
    if typ != "OK" or raw is None:
        return "fetch-failed"
    flags = " ".join(x.decode() for x in imaplib.ParseFlags(meta) if x != b"\\Recent")
    idate = re.search(rb'INTERNALDATE "([^"]+)"', meta)
    typ, data = t.append(quote(tf), f"({flags})" if flags else None,
                         f'"{idate.group(1).decode()}"' if idate else None, raw)
    return "copied" if typ == "OK" else f"append-failed: {data}"


def safe_logout(conn):
    try:
        conn.logout()
    except Exception:
        pass


def cmd_copy(src, tgt, senders):
    import time
    s = connect(src)
    t = connect(tgt)
    mails = matching_mails(s, src, senders)
    f, w, path = open_log("copy")
    counts = {"copied": 0, "already-on-target": 0, "failed": 0}
    for i, m in enumerate(mails, 1):
        tf = target_folder(tgt, m, senders)
        for attempt in range(1, 4):
            try:
                result = copy_one(s, t, m, tf)
                break
            except DROPPED as e:
                print(f"  Connection lost at mail {i} ({e}). Reconnecting ({attempt}/3)...")
                safe_logout(s)
                safe_logout(t)
                time.sleep(10 * attempt)
                s = connect(src)
                t = connect(tgt)
        else:
            result = "failed: connection kept dropping"
        log(w, result, m)
        f.flush()
        key = result if result in counts else "failed"
        counts[key] += 1
        if i % 25 == 0:
            print(f"  {i}/{len(mails)} done...")
    f.close()
    safe_logout(s)
    safe_logout(t)
    print(f"\nCopied {counts['copied']}, already there {counts['already-on-target']}, "
          f"failed {counts['failed']}. Originals were NOT touched.")
    print(f"Details: {path}")
    print("Next step: python mailmover.py verify")


def verified(src, tgt, senders, command):
    s = connect(src)
    t = connect(tgt)
    mails = matching_mails(s, src, senders)
    f, w, path = open_log(command)
    ok, missing = [], []
    current = None
    for m in mails:
        tf = target_folder(tgt, m, senders)
        if tf != current:
            typ, _ = t.select(quote(tf), readonly=True)
            current = tf if typ == "OK" else None
        if current and target_has(t, m, current):
            ok.append(m)
            log(w, "verified", m)
        else:
            missing.append(m)
            log(w, "NOT-on-target", m)
    f.close()
    t.logout()
    return s, ok, missing, path


def cmd_verify(src, tgt, senders):
    s, ok, missing, path = verified(src, tgt, senders, "verify")
    s.logout()
    print(f"\nVerified on target: {len(ok)} ({human(sum(m.size for m in ok))}). Not verified: {len(missing)}.")
    print(f"Details: {path}")
    if missing:
        print("Run 'copy' again for the missing ones. Mails not verified are never deleted.")


def cmd_delete(src, tgt, senders):
    s, ok, missing, path = verified(src, tgt, senders, "delete")
    print(f"\n{len(ok)} mails ({human(sum(m.size for m in ok))}) are verified on {tgt.user}.")
    print(f"{len(missing)} are not verified and will be kept.")
    if not ok:
        s.logout()
        return
    if UNATTENDED:
        print(f"--yes given: deleting {len(ok)} verified originals without asking.")
        answer = "YES"
    else:
        answer = input(f"Type YES to delete these {len(ok)} originals from {src.user}: ")
    if answer.strip() != "YES":
        print("Cancelled. Nothing deleted.")
        s.logout()
        return
    import time
    safe_logout(s)  # the connection may have gone idle while you read the prompt
    for folder in sorted({m.folder for m in ok}):
        uids = [m.uid for m in ok if m.folder == folder]
        for attempt in range(1, 4):
            try:
                s = connect(src)  # fresh connection; no password needed again
                select(s, folder, readonly=False)
                for part in chunks(uids, BATCH):
                    typ, data = s.uid("STORE", b",".join(part), "+FLAGS.SILENT", r"(\Deleted)")
                    if typ != "OK":
                        sys.exit(f"Marking for deletion failed in {folder}: {data}. Nothing more was expunged.")
                s.expunge()
                break
            except DROPPED as e:
                if attempt == 3:
                    sys.exit(f"Connection kept dropping in {folder} ({e}). Run delete again; it is safe to repeat.")
                print(f"  Connection lost ({e}). Reconnecting ({attempt}/3)...")
                safe_logout(s)
                time.sleep(10 * attempt)
        print(f"  {folder}: deleted {len(uids)}")
        safe_logout(s)
    print(f"Deleted {len(ok)} originals. Log: {path}")
    print("Tip: also empty the Trash folder in Telenet webmail if it is still counted in your quota.")


def cmd_top(src, tgt, senders, limit=40):
    """Read-only report: which senders and domains take the most space, across every folder."""
    import time
    from collections import defaultdict
    s = connect(src)
    typ, data = s.list()
    folders = []
    for line in data or []:
        m = re.match(rb'\((?P<flags>[^)]*)\) (?:"[^"]*"|NIL) (?P<name>.+)$', line or b"")
        if m and b"\\noselect" not in m.group("flags").lower():
            name = m.group("name").decode()
            folders.append(name[1:-1] if name.startswith('"') else name)
    by_addr = defaultdict(lambda: [0, 0])
    by_dom = defaultdict(lambda: [0, 0])
    by_folder = {}
    for folder in folders:
        for attempt in range(1, 4):
            try:
                select(s, folder, readonly=True)
                uids = uid_search(s, "ALL")
                break
            except DROPPED:
                safe_logout(s); time.sleep(10 * attempt); s = connect(src)
        else:
            sys.exit("Connection kept dropping. Run top again.")
        total = [0, 0]
        print(f"  {folder}: {len(uids)} mails...", flush=True)
        started = time.time()
        for n, part in enumerate(chunks(uids, 500), 1):
            if n % 4 == 0:  # every 2,000 mails
                done = min(n * 500, len(uids))
                print(f"    {folder}: {done}/{len(uids)} read, {human(total[1])} so far, "
                      f"{time.time() - started:.0f} s", flush=True)
            for attempt in range(1, 4):
                try:
                    typ, data = s.uid("FETCH", b",".join(part), "(RFC822.SIZE BODY.PEEK[HEADER.FIELDS (FROM)])")
                    break
                except DROPPED as e:
                    print(f"    Connection lost ({e}). Reconnecting ({attempt}/3)...")
                    safe_logout(s); time.sleep(10 * attempt); s = connect(src)
                    select(s, folder, readonly=True)
            else:
                sys.exit("Connection kept dropping. Run top again.")
            for item in data:
                if not isinstance(item, tuple):
                    continue
                meta, raw = item
                sm = re.search(rb"RFC822\.SIZE (\d+)", meta)
                size = int(sm.group(1)) if sm else 0
                addrs = [a.lower() for _, a in getaddresses(message_from_bytes(raw).get_all("From", []))]
                addr = addrs[0] if addrs and addrs[0] else "(no sender)"
                dom = addr.rpartition("@")[2] or addr
                for d, k in ((by_addr, addr), (by_dom, dom)):
                    d[k][0] += 1
                    d[k][1] += size
                total[0] += 1
                total[1] += size
        by_folder[folder] = total
    safe_logout(s)

    def show(title, d):
        print(f"\n{title}")
        for k, (c, sz) in sorted(d.items(), key=lambda x: -x[1][1])[:limit]:
            print(f"  {k:50} {c:7} mails  {human(sz):>10}")

    grand = sum(v[1] for v in by_folder.values())
    print(f"\n{src.user}: {sum(v[0] for v in by_folder.values())} mails, {human(grand)} in total. Nothing was changed.")
    show("By folder (largest first):", by_folder)
    show(f"Top {limit} sender domains by size:", by_dom)
    show(f"Top {limit} sender addresses by size:", by_addr)
    (HERE / "logs").mkdir(exist_ok=True)
    path = HERE / "logs" / f"{dt.datetime.now():%Y%m%d-%H%M%S}-top.csv"
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["kind", "name", "mails", "size_bytes", "size_mb"])
        for kind, d in (("folder", by_folder), ("domain", by_dom), ("address", by_addr)):
            for k, (c, sz) in sorted(d.items(), key=lambda x: -x[1][1]):
                w.writerow([kind, k, c, sz, round(sz / 1048576, 1)])
    print(f"\nFull list (every address and domain, opens in Excel): {path}")


def cmd_sync(src, tgt, senders):
    """copy + verify + delete in one go, for every sender in config.ini. Run it now and then."""
    cmd_copy(src, tgt, senders)
    cmd_delete(src, tgt, senders)  # verifies again and asks YES before deleting


def cmd_save_passwords(src, tgt, senders):
    """Store both passwords in Windows Credential Manager, after testing them."""
    try:
        import keyring
    except ImportError:
        sys.exit("First run: python -m pip install keyring")
    for acc in (src, tgt):
        pw = ask_password(acc)
        conn = _login(acc, pw)  # only save a password that works
        safe_logout(conn)
        keyring.set_password(KEYRING_SERVICE, acc.user, "".join(c for c in pw if ord(c) >= 32).strip())
        print(f"  Saved in Windows Credential Manager as '{KEYRING_SERVICE}' / {acc.user}.")


def cmd_dedupe(src, tgt, senders):
    """Remove exact duplicate copies on the TARGET mailbox (keeps the oldest copy). Asks YES."""
    t = connect(tgt)
    dupes = {}
    for folder in all_folders(t):
        select(t, folder, readonly=True)
        seen = {}
        for m in fetch_headers(t, folder, uid_search(t, "ALL")):
            key = (m.message_id, fingerprint(m), m.size)
            if key in seen:
                dupes.setdefault(folder, []).append(m)
            else:
                seen[key] = m
    total = sum(len(v) for v in dupes.values())
    f, w, path = open_log("dedupe")
    for ms in dupes.values():
        for m in ms:
            log(w, "duplicate", m)
    f.close()
    print(f"\n{total} duplicate copies found on {tgt.user} (the first copy of each mail is kept).")
    for folder, ms in dupes.items():
        print(f"  {folder}: {len(ms)}")
    print(f"Details: {path}")
    if not total or UNATTENDED:
        safe_logout(t)
        return
    if input(f"Type YES to delete these {total} extra copies from {tgt.user}: ").strip() != "YES":
        print("Cancelled. Nothing deleted.")
        safe_logout(t)
        return
    for folder, ms in dupes.items():
        select(t, folder, readonly=False)
        for part in chunks([m.uid for m in ms], BATCH):
            t.uid("STORE", b",".join(part), "+FLAGS.SILENT", r"(\Deleted)")
        t.expunge()
        print(f"  {folder}: removed {len(ms)}")
    safe_logout(t)


def cmd_organize(src, tgt, senders):
    """On the TARGET mailbox: move mails into one folder per sender-list entry (asks YES)."""
    if tgt.folder.strip().upper() != "GROUP":
        sys.exit("Set 'folder = GROUP' under [target] in config.ini first.")
    t = connect(tgt)
    look = Account("target", tgt.host, tgt.port, OWN_ADDRESS, "*")  # find your sent mails too
    mails = matching_mails(t, look, senders)
    moves = {}
    for m in mails:
        dest = target_folder(tgt, m, senders)
        if dest != m.folder:
            moves.setdefault((m.folder, dest), []).append(m)
    total = sum(len(v) for v in moves.values())
    f, w, path = open_log("organize")
    for (src_f, dest), ms in sorted(moves.items()):
        for m in ms:
            log(w, f"move to {dest}", m)
    f.close()
    print(f"\n{total} mails on {tgt.user} will be moved into their own folders:")
    per_dest = {}
    for (src_f, dest), ms in moves.items():
        per_dest[dest] = per_dest.get(dest, 0) + len(ms)
    for dest, c in sorted(per_dest.items()):
        print(f"  {dest:40} {c:6} mails")
    print(f"Details: {path}")
    if not total:
        safe_logout(t)
        return
    if not UNATTENDED and input(f"Type YES to move these {total} mails on {tgt.user}: ").strip() != "YES":
        print("Cancelled. Nothing moved.")
        safe_logout(t)
        return
    can_move = "MOVE" in getattr(t, "capabilities", ())
    import time
    for (src_f, dest), ms in sorted(moves.items()):
        uids = [m.uid for m in ms]
        for attempt in range(1, 4):
            try:
                ensure_folder(t, dest)
                select(t, src_f, readonly=False)
                for part in chunks(uids, BATCH):
                    ids = b",".join(part)
                    if can_move:
                        typ, data = t.uid("MOVE", ids, quote(dest))
                    else:
                        typ, data = t.uid("COPY", ids, quote(dest))
                        if typ == "OK":
                            typ, data = t.uid("STORE", ids, "+FLAGS.SILENT", r"(\Deleted)")
                    if typ != "OK":
                        sys.exit(f"Moving from {src_f} to {dest} failed: {data}. Run organize again.")
                if not can_move:
                    t.expunge()
                break
            except DROPPED as e:
                if attempt == 3:
                    sys.exit(f"Connection kept dropping ({e}). Run organize again; it continues where it stopped.")
                print(f"  Connection lost ({e}). Reconnecting ({attempt}/3)...")
                safe_logout(t)
                time.sleep(10 * attempt)
                t = connect(tgt)
                # mails already moved are no longer in src_f; MOVE of missing UIDs is harmless
        print(f"  {src_f} -> {dest}: {len(uids)}")
    safe_logout(t)
    print("Done. Tip: run 'python mailmover.py dedupe' if a run was interrupted.")


COMMANDS = {"test": cmd_test, "organize": cmd_organize, "dedupe": cmd_dedupe, "save-passwords": cmd_save_passwords, "top": cmd_top, "sync": cmd_sync, "list": cmd_list, "copy": cmd_copy, "verify": cmd_verify, "delete": cmd_delete}


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("command", choices=COMMANDS)
    p.add_argument("--sender", action="append", help="sender address, or a domain like bol.com for every address of that domain (repeatable)")
    p.add_argument("--config", default=str(HERE / "config.ini"))
    p.add_argument("--yes", action="store_true",
                   help="unattended (Task Scheduler): use saved passwords, delete verified mails without asking")
    a = p.parse_args()
    src, tgt, senders = load_config(Path(a.config))
    if a.sender:
        senders = [x.strip().lower() for x in a.sender]
    if a.command not in ("test", "top", "save-passwords", "dedupe") and not senders:
        sys.exit("No sender addresses given (config.ini [senders] or --sender).")
    global UNATTENDED
    UNATTENDED = a.yes
    print(f"=== {dt.datetime.now():%Y-%m-%d %H:%M} mailmover {a.command} ===")
    COMMANDS[a.command](src, tgt, senders)


if __name__ == "__main__":
    main()
