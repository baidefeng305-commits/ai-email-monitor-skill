"""Read-only local mail state for the AI email monitor prototype."""

import argparse
import email
import html
import imaplib
import json
import os
import re
import sqlite3
import sys
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo
from email import policy
from email.utils import parsedate_to_datetime
from pathlib import Path


BASE = Path(os.environ.get("AI_EMAIL_MONITOR_HOME", Path.cwd() / "ai-email-monitor-data")).resolve()
DB = BASE / "data" / "monitor.db"
CONFIG_XLSX = BASE / "config" / "邮箱绑定信息.xlsx"


def connect_db():
    DB.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    con.executescript(
        """
        CREATE TABLE IF NOT EXISTS messages (
          id INTEGER PRIMARY KEY,
          account TEXT NOT NULL,
          stable_id TEXT NOT NULL,
          subject TEXT NOT NULL DEFAULT '',
          sender TEXT NOT NULL DEFAULT '',
          received TEXT NOT NULL DEFAULT '',
          snippet TEXT NOT NULL DEFAULT '',
          first_seen TEXT NOT NULL,
          status TEXT NOT NULL DEFAULT 'pending',
          category TEXT,
          priority TEXT,
          summary TEXT,
          alerted_at TEXT,
          UNIQUE(account, stable_id)
        );
        CREATE TABLE IF NOT EXISTS sync_state (
          account TEXT PRIMARY KEY,
          last_success TEXT,
          uidvalidity TEXT,
          last_error TEXT
        );
        """
    )
    columns = {row[1] for row in con.execute("PRAGMA table_info(messages)")}
    if "alerted_at" not in columns:
        con.execute("ALTER TABLE messages ADD COLUMN alerted_at TEXT")
    return con


def now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def spreadsheet_accounts():
    if not CONFIG_XLSX.exists():
        return {}
    from openpyxl import load_workbook

    workbook = load_workbook(CONFIG_XLSX, read_only=True, data_only=True)
    try:
        sheet = workbook["邮箱配置"]
        rows = sheet.iter_rows(values_only=True)
        headers = None
        result = {}
        for row in rows:
            values = [str(item).strip() if item is not None else "" for item in row]
            if headers is None:
                if "邮箱类型" in values and "备注" in values and "邮箱地址" in values:
                    headers = {name: index for index, name in enumerate(values) if name}
                continue
            field = lambda name: values[headers[name]] if name in headers and headers[name] < len(values) else ""
            address = field("邮箱地址").lower()
            if not address:
                continue
            if not re.fullmatch(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", address):
                raise ValueError("Invalid email address in completed workbook")
            if address in result:
                raise ValueError("Duplicate email address in completed workbook")
            result[address] = {"provider": field("邮箱类型"), "note": field("备注"),
                               "authorization_code": field("授权码")}
        if headers is None:
            raise ValueError("Completed workbook has no account headers")
        return result
    finally:
        workbook.close()


def account_configs():
    return spreadsheet_accounts()


def display_name(account, configs=None):
    config = (configs if configs is not None else account_configs()).get(account.lower(), {})
    return str(config.get("note", "")).strip() or account


def read_qq_credentials():
    configs = account_configs()
    qq_accounts = [(address, config) for address, config in configs.items()
                   if config.get("provider", "").lower() in ("qq邮箱", "qq")]
    if len(qq_accounts) != 1:
        raise ValueError("Exactly one QQ account is required")
    address, config = qq_accounts[0]
    secret = str(config.get("authorization_code", "")).replace(" ", "")
    if not re.fullmatch(r"[A-Za-z0-9._%+-]+@qq\.com", address, re.I):
        raise ValueError("QQ address is missing or invalid")
    if not secret:
        raise ValueError("QQ authorization code is missing")
    return address.lower(), secret


def get_snippet(message):
    body = ""
    parts = message.walk() if message.is_multipart() else [message]
    for part in parts:
        if part.get_content_disposition() == "attachment":
            continue
        if part.get_content_type() == "text/plain":
            try:
                body = part.get_content()
                break
            except (LookupError, UnicodeError, ValueError):
                pass
    if not body:
        parts = message.walk() if message.is_multipart() else [message]
        for part in parts:
            if part.get_content_disposition() == "attachment":
                continue
            if part.get_content_type() == "text/html":
                try:
                    body = re.sub(r"<[^>]*>", " ", part.get_content())
                    break
                except (LookupError, UnicodeError, ValueError):
                    pass
    return redact_snippet(re.sub(r"\s+", " ", html.unescape(str(body))).strip())


def redact_snippet(value):
    # Remove links before truncation: authentication and attachment URLs often
    # carry secrets in their path or query string.
    value = re.sub(r"https?://[^\s<>\"']+", "[链接已隐藏]", value, flags=re.I)
    value = re.sub(r"(?i)\bpasscode\s+(?:\[已隐藏\]\s*)?[A-Za-z0-9]{4,12}\b",
                   "Passcode [已隐藏]", value)
    value = re.sub(r"(?i)(passcode|verification code|security code|验证码|校验码|口令)\s*[:：=]?\s*[A-Za-z0-9]{4,12}",
                   lambda match: match.group(1) + " [已隐藏]", value)
    value = re.sub(r"(?<!\d)\d{4,8}(?!\d)", "[数字已隐藏]", value)
    return value[:1500]


def sync_qq(con, initial_days=7):
    account, secret = read_qq_credentials()
    last = con.execute("SELECT last_success FROM sync_state WHERE account=?", (account,)).fetchone()
    if last and last["last_success"]:
        since = datetime.fromisoformat(last["last_success"]) - timedelta(days=2)
    else:
        since = datetime.now(timezone.utc) - timedelta(days=initial_days)
    client = None
    scanned = added = 0
    try:
        client = imaplib.IMAP4_SSL("imap.qq.com", 993, timeout=25)
        client.login(account, secret)
        status, _ = client.select("INBOX", readonly=True)
        if status != "OK":
            raise RuntimeError("QQ inbox unavailable")
        _, uid_data = client.response("UIDVALIDITY")
        uidvalidity = uid_data[0].decode() if uid_data and uid_data[0] else "unknown"
        status, result = client.uid("SEARCH", None, "SINCE", since.strftime("%d-%b-%Y"))
        if status != "OK":
            raise RuntimeError("QQ search failed")
        uids = result[0].split() if result and result[0] else []
        for uid in uids:
            scanned += 1
            status, data = client.uid("FETCH", uid, "(BODY.PEEK[])")
            if status != "OK":
                raise RuntimeError("QQ fetch failed")
            raw = next((item[1] for item in data if isinstance(item, tuple)), None)
            if raw is None:
                raise RuntimeError("QQ fetch returned no message")
            message = email.message_from_bytes(raw, policy=policy.default)
            message_id = str(message.get("Message-ID", "")).strip()
            stable_id = f"uid:{uidvalidity}:{uid.decode()}"
            received = ""
            try:
                received = parsedate_to_datetime(str(message.get("Date", ""))).astimezone(timezone.utc).isoformat()
            except (TypeError, ValueError, OverflowError):
                pass
            cursor = con.execute(
                """INSERT OR IGNORE INTO messages
                (account,stable_id,subject,sender,received,snippet,first_seen)
                VALUES (?,?,?,?,?,?,?)""",
                (account, stable_id, redact_snippet(str(message.get("Subject", "")))[:500],
                 redact_snippet(str(message.get("From", "")))[:500], received, get_snippet(message), now()),
            )
            added += cursor.rowcount
            con.commit()
        con.execute(
            """INSERT INTO sync_state(account,last_success,uidvalidity,last_error)
            VALUES (?,?,?,NULL) ON CONFLICT(account) DO UPDATE SET
            last_success=excluded.last_success,uidvalidity=excluded.uidvalidity,last_error=NULL""",
            (account, now(), uidvalidity),
        )
        con.commit()
        return {"account": account, "scanned": scanned, "new": added, "last_success": now()}
    except Exception as exc:
        con.execute(
            """INSERT INTO sync_state(account,last_error) VALUES (?,?)
            ON CONFLICT(account) DO UPDATE SET last_error=excluded.last_error""",
            (account, type(exc).__name__),
        )
        con.commit()
        raise
    finally:
        if client is not None:
            try:
                client.logout()
            except Exception:
                pass


def add_record(con, record):
    required = ("account", "stable_id")
    if any(not record.get(field) for field in required):
        raise ValueError("account and stable_id are required")
    cursor = con.execute(
        """INSERT OR IGNORE INTO messages
        (account,stable_id,subject,sender,received,snippet,first_seen)
        VALUES (?,?,?,?,?,?,?)""",
        (record["account"].lower(), record["stable_id"], redact_snippet(record.get("subject", ""))[:500],
         redact_snippet(record.get("sender", ""))[:500], record.get("received", ""),
         redact_snippet(record.get("snippet", "")), now()),
    )
    con.commit()
    return {"added": cursor.rowcount}


def main():
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="command", required=True)
    sync = sub.add_parser("sync-qq")
    sync.add_argument("--initial-days", type=int, default=7)
    pending = sub.add_parser("pending")
    pending.add_argument("--limit", type=int, default=30)
    add = sub.add_parser("add")
    add.add_argument("--json-file")
    has = sub.add_parser("has")
    has.add_argument("--account", required=True)
    has.add_argument("--stable-id", required=True)
    missing = sub.add_parser("missing")
    missing.add_argument("--account", required=True)
    window = sub.add_parser("window")
    window.add_argument("--account", required=True)
    window.add_argument("--initial-days", type=int, default=7)
    synced = sub.add_parser("set-sync")
    synced.add_argument("--account", required=True)
    mark = sub.add_parser("mark")
    mark.add_argument("--id", type=int, required=True)
    mark.add_argument("--category", required=True)
    mark.add_argument("--priority", required=True)
    mark.add_argument("--summary", required=True)
    sub.add_parser("status")
    sub.add_parser("labels")
    alerts = sub.add_parser("alerts")
    alerts.add_argument("--limit", type=int, default=30)
    mark_alert = sub.add_parser("mark-alert")
    mark_alert.add_argument("--id", type=int, required=True)
    sub.add_parser("redact-existing")
    report = sub.add_parser("report")
    report.add_argument("--hours", type=int, default=24)
    daily = sub.add_parser("daily")
    daily.add_argument("--date", help="Report timezone calendar date, YYYY-MM-DD; default today")
    daily.add_argument("--hours", type=int, help="Use a rolling received-time window instead of a calendar day")
    daily.add_argument("--timezone", default="Asia/Shanghai", help="IANA timezone, e.g. Asia/Shanghai or Asia/Seoul")
    args = parser.parse_args()
    con = connect_db()
    try:
        if args.command == "sync-qq":
            result = sync_qq(con, args.initial_days)
        elif args.command == "pending":
            rows = con.execute("SELECT * FROM messages WHERE status='pending' ORDER BY id LIMIT ?", (args.limit,))
            result = [dict(row) for row in rows]
        elif args.command == "add":
            payload = Path(args.json_file).read_text(encoding="utf-8") if args.json_file else sys.stdin.read()
            records = json.loads(payload)
            if isinstance(records, list):
                result = {"added": sum(add_record(con, item)["added"] for item in records)}
            else:
                result = add_record(con, records)
        elif args.command == "has":
            row = con.execute("SELECT id FROM messages WHERE account=? AND stable_id=?",
                              (args.account, args.stable_id)).fetchone()
            result = {"exists": row is not None, "id": row["id"] if row else None}
        elif args.command == "missing":
            ids = json.loads(sys.stdin.read())
            if not isinstance(ids, list) or any(not isinstance(item, str) for item in ids):
                raise ValueError("input must be a JSON list of IDs")
            found = set()
            for start in range(0, len(ids), 500):
                chunk = ids[start:start + 500]
                if chunk:
                    slots = ",".join("?" for _ in chunk)
                    rows = con.execute(f"SELECT stable_id FROM messages WHERE account=? AND stable_id IN ({slots})",
                                       (args.account, *chunk))
                    found.update(row[0] for row in rows)
            result = [item for item in ids if item not in found]
        elif args.command == "window":
            row = con.execute("SELECT last_success FROM sync_state WHERE account=?", (args.account,)).fetchone()
            since = (datetime.fromisoformat(row["last_success"]) - timedelta(days=2)
                     if row and row["last_success"] else datetime.now(timezone.utc) - timedelta(days=args.initial_days))
            result = {"after_date": since.strftime("%Y/%m/%d")}
        elif args.command == "set-sync":
            con.execute("""INSERT INTO sync_state(account,last_success,last_error) VALUES (?,?,NULL)
                           ON CONFLICT(account) DO UPDATE SET last_success=excluded.last_success,last_error=NULL""",
                        (args.account, now()))
            con.commit()
            result = {"account": args.account, "last_success": now()}
        elif args.command == "mark":
            con.execute("UPDATE messages SET status='analyzed',category=?,priority=?,summary=? WHERE id=?",
                        (args.category, args.priority, redact_snippet(args.summary)[:1000], args.id))
            con.commit()
            result = {"updated": con.total_changes}
        elif args.command == "report":
            cutoff = (datetime.now(timezone.utc) - timedelta(hours=args.hours)).isoformat()
            rows = con.execute("""SELECT id,account,subject,sender,received,status,category,priority,summary
                                  FROM messages WHERE first_seen>=? ORDER BY id""", (cutoff,))
            result = [dict(row) for row in rows]
        elif args.command == "daily":
            seoul = ZoneInfo(args.timezone)
            configs = account_configs()
            end = datetime.now(seoul)
            day = (datetime.strptime(args.date, "%Y-%m-%d").date() if args.date else end.date())
            start = end - timedelta(hours=args.hours) if args.hours else datetime.combine(day, datetime.min.time(), seoul)
            if not args.hours:
                end = min(end, start + timedelta(days=1))
            accounts = [row[0] for row in con.execute("SELECT account FROM sync_state ORDER BY account")]
            messages = []
            for row in con.execute("""SELECT id,account,subject,sender,received,status,
                                     category,priority,summary FROM messages ORDER BY id"""):
                item = dict(row)
                try:
                    received_at = datetime.fromisoformat(item["received"].replace("Z", "+00:00")).astimezone(seoul)
                except (TypeError, ValueError):
                    continue
                if start <= received_at < end:
                    item["display_name"] = display_name(item["account"], configs)
                    messages.append(item)
            per_account = []
            for account in accounts:
                subset = [item for item in messages if item["account"] == account]
                per_account.append({"account": account, "display_name": display_name(account, configs),
                                    "received": len(subset),
                                    "analyzed": sum(item["status"] == "analyzed" for item in subset),
                                    "important": sum(item["priority"] in ("P1", "P2") for item in subset)})
            result = {"date": day.isoformat(), "timezone": args.timezone,
                      "window_start": start.isoformat(timespec="seconds"),
                      "window_end": end.isoformat(timespec="seconds"),
                      "accounts": per_account, "messages": messages}
        elif args.command == "alerts":
            rows = con.execute("""SELECT id,account,subject,received,priority,summary
                                  FROM messages WHERE status='analyzed'
                                  AND priority IN ('P1','P2') AND alerted_at IS NULL
                                  ORDER BY id LIMIT ?""", (args.limit,))
            result = [dict(row) for row in rows]
        elif args.command == "mark-alert":
            cursor = con.execute("""UPDATE messages SET alerted_at=? WHERE id=?
                                    AND status='analyzed' AND priority IN ('P1','P2')
                                    AND alerted_at IS NULL""", (now(), args.id))
            con.commit()
            result = {"marked": cursor.rowcount}
        elif args.command == "labels":
            configs = account_configs()
            result = [{"account": account, "display_name": display_name(account, configs)}
                      for account in sorted(configs)]
        elif args.command == "redact-existing":
            rows = con.execute("SELECT id,snippet FROM messages")
            for row in rows:
                con.execute("UPDATE messages SET snippet=? WHERE id=?",
                            (redact_snippet(row["snippet"]), row["id"]))
            con.commit()
            result = {"redacted": con.total_changes}
        else:
            counts = con.execute("SELECT account,status,COUNT(*) AS n FROM messages GROUP BY account,status")
            configs = account_configs()
            result = {"counts": [dict(row) | {"display_name": display_name(row["account"], configs)}
                                 for row in counts],
                      "sync": [dict(row) for row in con.execute("SELECT * FROM sync_state")]}
        print(json.dumps(result, ensure_ascii=False))
        return 0
    except Exception as exc:
        print(json.dumps({"error": type(exc).__name__, "message": str(exc) if isinstance(exc, ValueError) else "operation failed"}))
        return 1
    finally:
        con.close()


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
