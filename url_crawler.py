"""
Telegram Firebase / Vercel URL crawler.

Scans the message history of Telegram groups/channels you belong to and lists
every Firebase- or Vercel-hosted URL that was shared there. Output is an Excel
workbook:

  * "Summary"  - one row per chat: chat name | Firebase URLs | Vercel URLs
  * "Unique Addresses" - one row per distinct address across all chats
  * "All URLs" - one row per unique URL per chat, with platform, times seen,
                 first/last seen date, sender, and a link to the first message.

URLs are found in message text/captions, hidden hyperlinks (text links),
inline buttons and link previews. Links written without "https://" are caught
too (e.g. "myapp.web.app").

USAGE
-----
    pip install -r requirements.txt
    # .env with API_ID / API_HASH / PHONE (same as telegram-message-ranker)

    python url_crawler.py                       # pick chats from a numbered list
    python url_crawler.py --all                 # every group + channel you're in
    python url_crawler.py --chat @somechat      # one chat (repeat --chat for more)
    python url_crawler.py --all --limit 5000    # scan at most 5000 msgs per chat

To reuse the ranker's login instead of logging in again:

    python url_crawler.py --env ..\\telegram-message-ranker\\.env ^
        --session ..\\telegram-message-ranker\\session

(Don't run both tools on the same session file at the same time.)
"""

import argparse
import asyncio
import json
import os
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from urllib.parse import urlsplit

from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from telethon import TelegramClient, utils
from telethon.errors import FloodWaitError
from telethon.tl.types import (
    Channel,
    Chat,
    MessageEntityTextUrl,
    MessageEntityUrl,
    MessageMediaWebPage,
    MessageService,
    User,
)

# --------------------------------------------------------------------------- #
# URL patterns
# --------------------------------------------------------------------------- #
# Host suffix -> platform. Subdomain is required (e.g. foo.web.app).
PLATFORM_SUFFIXES = {
    "Firebase": [
        "firebaseapp.com",          # Firebase Hosting (legacy domain)
        "web.app",                  # Firebase Hosting
        "firebaseio.com",           # Realtime Database
        "firebasedatabase.app",     # Realtime Database (regional)
        "firebasestorage.app",      # Cloud Storage for Firebase (new buckets)
    ],
    "Vercel": [
        "vercel.app",               # Vercel deployments
        "now.sh",                   # legacy Vercel (ZEIT Now) deployments
    ],
}
# Exact hosts (no subdomain) that are also Firebase.
FIREBASE_EXACT_HOSTS = {"firebasestorage.googleapis.com"}

_suffix_alt = "|".join(
    re.escape(s) for sufs in PLATFORM_SUFFIXES.values() for s in sufs
)
URL_RE = re.compile(
    r"(?:https?://)?"
    r"(?:"
    r"(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+(?:" + _suffix_alt + r")"
    r"|firebasestorage\.googleapis\.com"
    r")"
    r"(?![a-z0-9-]|\.[a-z0-9])"   # reject e.g. x.web.app.evil.com
    r"(?::\d{1,5})?"
    r"(?:[/?#][^\s<>\"'`]*)?",
    re.IGNORECASE,
)
_TRAILING_JUNK = ".,;:!?)]}>'\"*_~|"

# Any link with a scheme or "www." (used with --all-urls). Bare domains such as
# "example.com" are still caught: Telegram marks them as URL entities.
GENERIC_RE = re.compile(r"(?:https?://|www\.)[^\s<>\"'`]+", re.IGNORECASE)
TELEGRAM_HOSTS = {"t.me", "telegram.me", "telegram.dog", "telegra.ph"}
_HOST_OK = re.compile(
    r"(?:[\w-]+\.)+(?:[^\W\d_]{2,}|xn--[a-z0-9-]+)|\d{1,3}(?:\.\d{1,3}){3}"
)
PLATFORM_ORDER = ["Firebase", "Vercel", "Telegram", "Other"]


def classify_host(host: str) -> str | None:
    host = host.lower().rstrip(".")
    if host in FIREBASE_EXACT_HOSTS:
        return "Firebase"
    for platform, suffixes in PLATFORM_SUFFIXES.items():
        for s in suffixes:
            if host.endswith("." + s):
                return platform
    return None


def normalize(raw: str, any_url: bool = False) -> tuple[str, str] | None:
    """Clean up a matched URL. Returns (normalized_url, platform) or None.

    Without any_url only Firebase/Vercel URLs are accepted; with it every
    http(s) link is, labelled Firebase / Vercel / Telegram / Other.
    """
    url = raw.strip().rstrip(_TRAILING_JUNK)
    # Unbalanced "(" inside a URL is fine, but strip a dangling ")" from prose.
    while url.endswith(")") and url.count("(") < url.count(")"):
        url = url[:-1]
    if re.match(r"(?:mailto|tg|tel|sms):", url, re.IGNORECASE):
        return None
    if not re.match(r"https?://", url, re.IGNORECASE):
        if re.match(r"[a-z][a-z0-9+.-]*://", url, re.IGNORECASE):
            return None  # ftp://, intent://, etc.
        url = "https://" + url
    try:
        parts = urlsplit(url)
        port = parts.port
    except ValueError:
        return None
    host = (parts.hostname or "").lower().rstrip(".")
    platform = classify_host(host)
    if not platform:
        if not any_url or not _HOST_OK.fullmatch(host):
            return None
        platform = "Telegram" if host in TELEGRAM_HOSTS else "Other"
    parts = parts._replace(netloc=host + (f":{port}" if port else ""))
    rebuilt = f"{parts.scheme.lower()}://{parts.netloc}{parts.path}"
    if parts.query:
        rebuilt += "?" + parts.query
    if parts.fragment:
        rebuilt += "#" + parts.fragment
    if rebuilt.endswith("/") and parts.path == "/" and not parts.query and not parts.fragment:
        rebuilt = rebuilt[:-1]  # https://x.web.app/ == https://x.web.app
    return rebuilt, platform


def extract_from_text(text: str, any_url: bool = False) -> list[tuple[str, str]]:
    found: dict[str, str] = {}
    patterns = (URL_RE, GENERIC_RE) if any_url else (URL_RE,)
    for pat in patterns:
        for m in pat.finditer(text or ""):
            n = normalize(m.group(0), any_url)
            if n:
                found.setdefault(*n)
    return list(found.items())


def extract_from_message(msg, any_url: bool = False) -> list[tuple[str, str]]:
    """All matching URLs in a message, from every place a link can hide."""
    text = msg.message or ""
    links: list[str] = []  # strings that are a single link each

    for ent in msg.entities or []:
        if isinstance(ent, MessageEntityTextUrl):           # hidden hyperlink
            links.append(ent.url)
        elif isinstance(ent, MessageEntityUrl):             # visible link
            # Offsets are in UTF-16 code units.
            u16 = text.encode("utf-16-le")
            links.append(
                u16[ent.offset * 2:(ent.offset + ent.length) * 2].decode(
                    "utf-16-le", errors="ignore"
                )
            )

    markup = getattr(msg, "reply_markup", None)             # inline buttons
    for row in getattr(markup, "rows", None) or []:
        for btn in row.buttons:
            url = getattr(btn, "url", None)
            if url:
                links.append(url)

    if isinstance(msg.media, MessageMediaWebPage):           # link preview
        v = getattr(msg.media.webpage, "url", None)
        if v:
            links.append(v)

    found: dict[str, str] = dict(extract_from_text(text, any_url))
    for link in links:
        if any_url:
            n = normalize(link, True)     # e.g. bare "example.com" entity
            if n:
                found.setdefault(*n)
        else:
            for url, platform in extract_from_text(link):
                found.setdefault(url, platform)
    return list(found.items())


# --------------------------------------------------------------------------- #
# Crawl
# --------------------------------------------------------------------------- #
@dataclass
class Hit:
    url: str
    platform: str
    count: int = 0
    first_date: datetime | None = None
    last_date: datetime | None = None
    first_msg_id: int | None = None
    first_sender: str = ""


@dataclass
class ChatResult:
    title: str
    username: str | None
    chat_id: int
    kind: str
    scanned: int = 0
    hits: dict[str, Hit] = field(default_factory=dict)
    error: str = ""


def _sender_label(sender) -> str:
    if sender is None:
        return "Anonymous"
    uname = getattr(sender, "username", None)
    name = getattr(sender, "title", None) or " ".join(
        p for p in (getattr(sender, "first_name", None), getattr(sender, "last_name", None)) if p
    )
    if uname:
        return f"{name} (@{uname})" if name else f"@{uname}"
    return name or f"id {getattr(sender, 'id', '?')}"


async def crawl_chat(
    client, entity, kind: str, limit: int | None, any_url: bool = False
) -> ChatResult:
    res = ChatResult(
        title=chat_title(entity),
        username=getattr(entity, "username", None),
        chat_id=utils.get_peer_id(entity),
        kind=kind,
    )
    try:
        # Newest -> oldest, so the last update of first_* is the oldest message.
        async for msg in client.iter_messages(entity, limit=limit):
            res.scanned += 1
            if res.scanned % 1000 == 0:
                print(f"  ...scanned {res.scanned}, {len(res.hits)} unique URLs so far")
            if isinstance(msg, MessageService):
                continue
            urls = extract_from_message(msg, any_url)
            if not urls:
                continue
            sender = None
            try:
                sender = await msg.get_sender()
            except Exception:
                pass
            for url, platform in urls:
                h = res.hits.get(url)
                if h is None:
                    h = res.hits[url] = Hit(url, platform, last_date=msg.date)
                h.count += 1
                h.first_date = msg.date
                h.first_msg_id = msg.id
                h.first_sender = _sender_label(sender)
    except FloodWaitError as e:
        res.error = f"rate limited (wait {e.seconds}s); partial results"
        print(f"  ! Telegram rate limit: wait {e.seconds}s. Keeping partial results.")
    except Exception as e:
        res.error = str(e)
        print(f"  ! error: {e}")
    return res


def message_link(res: ChatResult, msg_id: int | None) -> str:
    if not msg_id or res.kind in ("private", "bot"):
        return ""  # one-to-one chats have no shareable message links
    if res.username:
        return f"https://t.me/{res.username}/{msg_id}"
    cid = str(res.chat_id)
    if cid.startswith("-100"):
        return f"https://t.me/c/{cid[4:]}/{msg_id}"
    return ""  # legacy small groups have no message links


# --------------------------------------------------------------------------- #
# Excel output
# --------------------------------------------------------------------------- #
CELL_LIMIT = 32_000  # Excel's hard cap is 32,767 chars per cell
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def _join_urls(urls: list[str]) -> str:
    out, size = [], 0
    for i, u in enumerate(urls):
        if size + len(u) + 1 > CELL_LIMIT - 80:
            out.append(f"... +{len(urls) - i} more (see 'All URLs' sheet)")
            break
        out.append(u)
        size += len(u) + 1
    return "\n".join(out)


def _style_header(ws, widths: list[int]) -> None:
    for i, w in enumerate(widths, 1):
        c = ws.cell(row=1, column=i)
        c.fill, c.font = HEADER_FILL, HEADER_FONT
        c.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_excel(
    results: list[ChatResult], path: str, include_empty: bool, any_url: bool = False
) -> None:
    wb = Workbook()
    platforms = PLATFORM_ORDER if any_url else ["Firebase", "Vercel"]

    ws = wb.active
    ws.title = "Summary"
    ws.append(
        ["Chat"]
        + [f"{p} URLs" for p in platforms]
        + [f"# {p}" for p in platforms]
        + ["Type", "Username", "Chat ID", "Messages scanned", "Note"]
    )
    for r in results:
        by_plat = {
            p: sorted(h.url for h in r.hits.values() if h.platform == p) for p in platforms
        }
        if not (r.hits or include_empty or r.error):
            continue
        ws.append(
            [r.title]
            + [_join_urls(by_plat[p]) for p in platforms]
            + [len(by_plat[p]) for p in platforms]
            + [r.kind, f"@{r.username}" if r.username else "", r.chat_id, r.scanned, r.error]
        )
    wrap = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = wrap
    _style_header(
        ws, [36] + [60] * len(platforms) + [11] * len(platforms) + [10, 22, 18, 16, 30]
    )

    ws2 = wb.create_sheet("All URLs")
    ws2.append([
        "Chat", "Platform", "URL", "Host", "Times shared",
        "First seen (UTC)", "Last seen (UTC)", "First shared by", "First message link",
    ])
    for r in results:
        for h in sorted(r.hits.values(), key=lambda h: (h.platform, h.url)):
            link = message_link(r, h.first_msg_id)
            ws2.append([
                r.title, h.platform, h.url, urlsplit(h.url).hostname or "", h.count,
                h.first_date.replace(tzinfo=None) if h.first_date else None,
                h.last_date.replace(tzinfo=None) if h.last_date else None,
                h.first_sender, link,
            ])
            if link:
                ws2.cell(row=ws2.max_row, column=9).hyperlink = link
    for row in ws2.iter_rows(min_row=2, min_col=6, max_col=7):
        for c in row:
            c.number_format = "yyyy-mm-dd hh:mm"
    _style_header(ws2, [36, 10, 70, 40, 13, 18, 18, 30, 40])

    add_addresses_sheet(wb, (
        (r.chat_id, r.title, h.platform, h.url, h.count, h.first_date, h.last_date)
        for r in results for h in r.hits.values()
    ))

    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb.save(path)


def address_type(host: str, platform: str) -> str:
    if platform == "Vercel":
        return "Vercel app"
    if host.endswith((".firebaseio.com", ".firebasedatabase.app")):
        return "Realtime Database"
    if "firebasestorage" in host:
        return "Storage"
    if platform == "Firebase":
        return "Hosting"
    return platform


def add_addresses_sheet(wb, rows) -> None:
    """One row per distinct address (host) across all chats: how many chats
    shared it, how often, when, and which chats.

    rows: (chat_key, chat_title, platform, url, times_shared, first_date, last_date)
    """
    agg: dict[str, dict] = {}
    for chat_key, title, platform, url, count, first, last in rows:
        host = urlsplit(url).hostname or ""
        d = agg.setdefault(host, {"platform": platform, "urls": set(), "shares": 0,
                                  "chats": {}, "first": None, "last": None})
        d["urls"].add(url)
        d["shares"] += count or 0
        d["chats"][chat_key] = title
        if first and (d["first"] is None or first < d["first"]):
            d["first"] = first
        if last and (d["last"] is None or last > d["last"]):
            d["last"] = last

    ws = wb.create_sheet("Unique Addresses", 1)  # right after Summary
    ws.append(["Address", "Platform", "Type", "# Chats", "Times shared", "Unique URLs",
               "First seen (UTC)", "Last seen (UTC)", "Chats"])
    naive = lambda d: d.replace(tzinfo=None) if d and d.tzinfo else d
    for host, d in sorted(agg.items(),
                          key=lambda kv: (-len(kv[1]["chats"]), -kv[1]["shares"], kv[0])):
        ws.append([
            host, d["platform"], address_type(host, d["platform"]), len(d["chats"]),
            d["shares"], len(d["urls"]), naive(d["first"]), naive(d["last"]),
            _join_urls(sorted(set(d["chats"].values()), key=str.lower)),
        ])
    for row in ws.iter_rows(min_row=2, min_col=7, max_col=7 + 1):
        for c in row:
            c.number_format = "yyyy-mm-dd hh:mm"
    for row in ws.iter_rows(min_row=2, min_col=9, max_col=9):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    _style_header(ws, [48, 10, 18, 10, 13, 12, 18, 18, 60])


# --------------------------------------------------------------------------- #
# Chat selection (same picker as telegram-message-ranker)
# --------------------------------------------------------------------------- #
def chat_kind(e) -> str:
    if isinstance(e, User):
        return "bot" if e.bot else "private"
    if isinstance(e, Channel) and getattr(e, "broadcast", False):
        return "channel"
    return "group"


def chat_title(e) -> str:
    if isinstance(e, User):
        if e.is_self:
            return "Saved Messages"
        name = " ".join(p for p in (e.first_name, e.last_name) if p)
        if name:
            return name
        return f"@{e.username}" if e.username else f"user {e.id}"
    return getattr(e, "title", None) or f"chat {getattr(e, 'id', '?')}"


async def list_dialogs(client, include_private: bool = False):
    chats = []
    async for dialog in client.iter_dialogs():
        e = dialog.entity
        if isinstance(e, User):
            if include_private:
                chats.append((e, chat_kind(e)))
        elif isinstance(e, (Chat, Channel)):
            chats.append((e, chat_kind(e)))
    return chats


def parse_selection(text: str, n: int) -> list[int]:
    text = text.strip().lower()
    if text in ("a", "all", "*"):
        return list(range(1, n + 1))
    picked: set[int] = set()
    for part in text.replace(" ", "").split(","):
        if "-" in part:
            a, b = part.split("-", 1)
            if a.isdigit() and b.isdigit():
                picked.update(i for i in range(int(a), int(b) + 1) if 1 <= i <= n)
        elif part.isdigit() and 1 <= int(part) <= n:
            picked.add(int(part))
    return sorted(picked)


async def pick_chats(client, include_private: bool = False):
    chats = await list_dialogs(client, include_private)
    if not chats:
        print("You are not in any groups or channels.")
        return []
    print("\nYour groups & channels:")
    print("-" * 66)
    for i, (c, kind) in enumerate(chats, 1):
        uname = f"@{c.username}" if getattr(c, "username", None) else "(private)"
        print(f"  [{i}] ({kind}) {chat_title(c)}  {uname}")
    print("-" * 66)
    idx = parse_selection(input("Select chats to scan (e.g. 1,3,5  or  2-6  or  'all'): "), len(chats))
    return [chats[i - 1] for i in idx]


async def resolve(client, chat_arg: str):
    try:
        target = int(chat_arg) if chat_arg.lstrip("-").isdigit() else chat_arg
        e = await client.get_entity(target)
        return e, chat_kind(e)
    except Exception as ex:
        print(f"Could not resolve chat '{chat_arg}': {ex}")
        return None


# --------------------------------------------------------------------------- #
# entrypoint
# --------------------------------------------------------------------------- #
async def main() -> None:
    p = argparse.ArgumentParser(description="List Firebase / Vercel URLs shared in Telegram chats")
    p.add_argument("--chat", action="append", help="@username, link or numeric id (repeatable)")
    p.add_argument("--all", action="store_true", help="Scan every group/channel you're in")
    p.add_argument("--limit", type=int, help="Max messages to scan per chat (default: all)")
    p.add_argument("--out", default="output", help="Folder for the Excel file")
    p.add_argument("--include-empty", action="store_true",
                   help="Also list chats where no URLs were found")
    p.add_argument("--env", default=".env", help="Path to .env with API_ID/API_HASH/PHONE")
    p.add_argument("--session", default="session", help="Telethon session file (without .session)")
    p.add_argument("--phone", help="Phone number of the account to use (overrides PHONE in .env)")
    p.add_argument("--all-urls", action="store_true",
                   help="List EVERY URL (Firebase/Vercel/Telegram/Other), not just Firebase/Vercel")
    p.add_argument("--include-private", action="store_true",
                   help="Also scan one-to-one chats (people, bots, Saved Messages)")
    p.add_argument("--fresh", action="store_true",
                   help="Ignore saved progress from an interrupted run and start over")
    p.add_argument("--login-only", action="store_true",
                   help="Just log in (creates the session file) and exit")
    args = p.parse_args()

    # Chat titles often contain emoji/fancy Unicode; don't crash a cp1252 console.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass

    load_dotenv(args.env)
    api_id, api_hash = os.getenv("API_ID"), os.getenv("API_HASH")
    phone = args.phone or os.getenv("PHONE")
    if not api_id or not api_hash:
        print(f"Missing API_ID / API_HASH in '{args.env}'. Copy .env.example to .env and fill it in.")
        return

    # Telethon sleeps through rate limits shorter than this instead of failing.
    client = TelegramClient(args.session, int(api_id), api_hash, flood_sleep_threshold=300)
    if phone:
        await client.start(phone=phone)
    else:
        await client.start()  # prompts for a phone only if not logged in yet
    me = await client.get_me()
    print(f"Logged in as {me.first_name} (@{me.username})")
    if args.login_only:
        print(f"Session saved to {args.session}.session")
        await client.disconnect()
        return

    # Progress is checkpointed after every chat, so an interrupted run (crash,
    # reboot, closed lid) continues where it stopped when started again with
    # the same options. --fresh ignores the checkpoint.
    prefix = "all_urls" if args.all_urls else "firebase_vercel_urls"
    account = me.username or str(me.id)
    ckpt_path = os.path.join(args.out, f".checkpoint_{prefix}_{account}.json")
    options = {"all_urls": args.all_urls, "include_private": args.include_private,
               "limit": args.limit}
    state = None if args.fresh else load_checkpoint(ckpt_path, options)
    if state:
        results_by_id = {r.chat_id: r for r in state["results"]}
        done: set[int] = set(state["done"])
        xlsx_path = state["xlsx_path"]
        print(f"Resuming: {len(done)} chat(s) already done, saving to {xlsx_path}")
    else:
        results_by_id, done = {}, set()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        xlsx_path = os.path.join(args.out, f"{prefix}_{account}_{stamp}.xlsx")

    def save(final: bool = False, excel: bool = True) -> None:
        results = list(results_by_id.values())
        try:
            save_checkpoint(ckpt_path, options, xlsx_path, results, done)
        except OSError as e:
            # Never stop the crawl over a save; the next chat's save retries.
            print(f"  ! couldn't save progress ({e}); will retry after the next chat")
        if not (excel or final):
            return
        try:
            write_excel(results, xlsx_path, args.include_empty, args.all_urls)
        except PermissionError:
            if final:
                print(f"! Couldn't write {xlsx_path} (open in Excel?). Close it and re-run "
                      "the same command to write it again.")

    finished = False
    try:
        if args.chat:
            selected = [r for r in [await resolve(client, c) for c in args.chat] if r]
        elif args.all:
            selected = await list_dialogs(client, args.include_private)
        else:
            selected = await pick_chats(client, args.include_private)
        if not selected:
            print("Nothing to scan.")
            return

        plats = PLATFORM_ORDER if args.all_urls else ["Firebase", "Vercel"]
        for i, (entity, kind) in enumerate(selected, 1):
            cid = utils.get_peer_id(entity)
            if cid in done:
                continue
            print(f"[{i}/{len(selected)}] ({kind}) {chat_title(entity)}")
            res = await crawl_chat(client, entity, kind, args.limit, args.all_urls)
            counts = ", ".join(f"{sum(h.platform == p for h in res.hits.values())} {p}"
                               for p in plats)
            print(f"  scanned {res.scanned} messages -> {counts}")
            results_by_id[cid] = res
            if not res.error:
                done.add(cid)  # chats that errored are retried on the next run
            # Progress file every chat; the (slower) Excel rewrite only when
            # something new was found, or every 50 chats.
            save(excel=bool(res.hits) or i % 50 == 0)
        finished = True
    except (KeyboardInterrupt, asyncio.CancelledError):
        print("\nStopped early. Run the same command again to continue.")
    finally:
        await client.disconnect()
        if results_by_id:
            save(final=True)
            total = sum(len(r.hits) for r in results_by_id.values())
            print(f"\n{'Done' if finished else 'Saved progress'}. {total} unique URLs "
                  f"across {len(results_by_id)} chat(s).")
            print(f"Excel: {xlsx_path}")
        if finished and os.path.exists(ckpt_path):
            os.remove(ckpt_path)


# --------------------------------------------------------------------------- #
# Checkpoint (resume after interruption)
# --------------------------------------------------------------------------- #
def _dt(v: str | None) -> datetime | None:
    return datetime.fromisoformat(v) if v else None


def save_checkpoint(path, options, xlsx_path, results, done) -> None:
    data = {
        "options": options,
        "xlsx_path": xlsx_path,
        "done": sorted(done),
        "results": [
            {
                "title": r.title, "username": r.username, "chat_id": r.chat_id,
                "kind": r.kind, "scanned": r.scanned, "error": r.error,
                "hits": [
                    {
                        "url": h.url, "platform": h.platform, "count": h.count,
                        "first_date": h.first_date.isoformat() if h.first_date else None,
                        "last_date": h.last_date.isoformat() if h.last_date else None,
                        "first_msg_id": h.first_msg_id, "first_sender": h.first_sender,
                    }
                    for h in r.hits.values()
                ],
            }
            for r in results
        ],
    }
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    # Atomic, so a crash mid-write never corrupts the checkpoint. OneDrive or
    # antivirus can lock the file for a moment while syncing/scanning: retry.
    for attempt in range(10):
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            if attempt == 9:
                raise
            time.sleep(0.5 * (attempt + 1))


def load_checkpoint(path, options) -> dict | None:
    if not os.path.exists(path):
        return None
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError) as e:
        print(f"! Ignoring unreadable checkpoint {path}: {e}")
        return None
    old = data.get("options") or {}
    same = all(old.get(k) == v for k, v in options.items() if k != "limit")
    # Chats finished with a higher (or no) message cap cover a lower one, so a
    # run can resume after the cap is lowered, but not after it is raised.
    old_lim, new_lim = old.get("limit"), options.get("limit")
    limit_ok = old_lim is None or (new_lim is not None and new_lim <= old_lim)
    if not (same and limit_ok):
        print("! Checkpoint was made with different options; starting fresh.")
        return None
    data["options"] = options
    results = []
    for r in data["results"]:
        cr = ChatResult(r["title"], r["username"], r["chat_id"], r["kind"],
                        r["scanned"], error=r["error"])
        for h in r["hits"]:
            cr.hits[h["url"]] = Hit(
                h["url"], h["platform"], h["count"], _dt(h["first_date"]),
                _dt(h["last_date"]), h["first_msg_id"], h["first_sender"],
            )
        results.append(cr)
    return {"results": results, "done": data["done"], "xlsx_path": data["xlsx_path"]}


if __name__ == "__main__":
    asyncio.run(main())
