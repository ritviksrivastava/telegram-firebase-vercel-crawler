# Telegram Firebase / Vercel URL Crawler

Scans the message history of Telegram groups and channels you belong to and lists
every **Firebase** and **Vercel** URL shared there, in an Excel workbook.

Companion to `telegram-message-ranker`. It uses the same login (`.env` + Telethon
session) and the same chat picker.

## What counts as a match

| Platform | Hosts |
|----------|-------|
| Firebase | `*.web.app`, `*.firebaseapp.com`, `*.firebaseio.com`, `*.firebasedatabase.app`, `*.firebasestorage.app`, `firebasestorage.googleapis.com` |
| Vercel   | `*.vercel.app`, `*.now.sh` |

Links are found in message text and captions, hidden hyperlinks, inline buttons,
and link previews. Links written without `https://` (e.g. `myapp.web.app`) are
caught too. URLs are de-duplicated per chat.

## Setup

```powershell
pip install -r requirements.txt
```

Copy `.env.example` to `.env` and fill in `API_ID`, `API_HASH`, `PHONE`. The first
run asks for a Telegram login code. You can skip that by pointing at the ranker's
existing login (see below).

## Usage

```powershell
python url_crawler.py                        # pick chats from a numbered list (1,3,5 / 2-6 / all)
python url_crawler.py --all                  # every group + channel you're in
python url_crawler.py --chat @somechat       # specific chat(s); repeat --chat for more
python url_crawler.py --all --limit 5000     # scan at most 5000 messages per chat
python url_crawler.py --all --include-empty  # also list chats with no URLs
python url_crawler.py --all --include-private --limit 10000   # every chat incl. people & bots, max 10k msgs each
```

### Options

| Flag | What it does |
|------|--------------|
| `--chat X` | Crawl only this chat (`@username`, `t.me` link or numeric id). Repeatable. |
| `--all` | Crawl every group and channel without asking. |
| `--include-private` | Also crawl one-to-one chats, bots and Saved Messages. |
| `--limit N` | Scan at most the newest N messages per chat. |
| `--include-empty` | List chats with no matches in the Summary sheet too. |
| `--all-urls` | Collect every link, not only Firebase and Vercel ones. |
| `--out DIR` | Output folder (default `output`). |
| `--env FILE` | `.env` file with `API_ID`, `API_HASH`, `PHONE` (default `.env`). |
| `--session NAME` | Telethon session file to use (default `session`). |
| `--phone NUMBER` | Phone number for this session (overrides `PHONE` in `.env`). |
| `--login-only` | Log in, save the session, and exit. |
| `--fresh` | Ignore any saved progress and start over. |

Reuse the ranker's login:

```powershell
python url_crawler.py --env ..\telegram-message-ranker\.env --session ..\telegram-message-ranker\session
```

Don't run both tools on the same session file at the same time, because Telethon
locks it.

### A second Telegram account

Give each account its own session file. Log in once (you'll be asked for the
login code, and the 2FA password if set):

```powershell
python url_crawler.py --env ..\telegram-message-ranker\.env --session second --phone +<phone-number> --login-only
```

Then crawl with that account by passing the same `--session` (and `--phone`):

```powershell
python url_crawler.py --all --env ..\telegram-message-ranker\.env --session second --phone +<phone-number>
```

The Excel file name includes the account's username, so runs from different
accounts don't get mixed up. `--include-private` also scans one-to-one chats
(people, bots, Saved Messages). `--all-urls` lists every link instead of just
Firebase and Vercel ones.

### Long crawls: saving and resuming

Progress is saved to `output/.checkpoint_*.json` after every chat, and the Excel
file is updated as URLs are found. If a crawl is interrupted (crash, reboot,
sleep, Ctrl+C), run **the same command again** and it continues from where it
stopped, writing to the same Excel file. Chats that failed are retried. The
checkpoint is deleted once a crawl finishes. Use `--fresh` to ignore it and
start over.

## Output

`output/firebase_vercel_urls_<account>_<timestamp>.xlsx` has three sheets:

- **Summary**: one row per chat. *Chat* · *Firebase URLs* · *Vercel URLs*
  (one URL per line in the cell) · counts · type · username · chat id · messages scanned.
- **Unique Addresses**: one row per distinct address (e.g. `x-default-rtdb.firebaseio.com`)
  across all chats, with its type (Realtime Database / Hosting / Storage / Vercel app),
  how many chats shared it, times shared, first and last seen, and the chats' names.
  Sorted by number of chats, so addresses spread across many chats come first.
- **All URLs**: one row per unique URL per chat, with platform, host, times
  shared, first and last seen date, who first shared it, and a clickable link to
  that message.
