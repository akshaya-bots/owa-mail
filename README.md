# owa-mail

A command-line tool that lets you, or an AI agent you run, read, search, sort and draft mail in a Microsoft 365
mailbox through **Outlook on the web**, using your own signed-in browser.

## Why it exists

The usual ways for a program to reach Microsoft 365 mail are Microsoft Graph, IMAP, or an OAuth app you approve.
Some organizations, often universities, block all three for students and staff. Outlook on the web still works in a
browser, though, and the web page talks to Exchange through its own JSON endpoint (`/owa/service.svc`).

owa-mail drives that. It opens your own browser profile, where you are already signed in to Outlook web, and from
inside that page it makes the same calls the page makes itself. It never sees or types your password. It does not
use Graph, IMAP or any app registration.

## What it can and cannot do

It can:
- list folders; list, search and read messages (read shows attachment names and sizes, not their contents);
- show a whole conversation, or every message to or from one address;
- move, archive, flag/unflag, mark read/unread;
- delete softly (moves to Deleted Items, with an undo command);
- save new drafts and reply drafts (with file attachments and one inline image);
- create folders; list, add and delete simple "move to folder" inbox rules.

It cannot:
- **send mail.** There is no send command. An agent can only save a draft. You send it yourself from Outlook, or,
  if you set up the optional Telegram step below, the agent asks and you tap ✅ Send on your phone.
- permanently delete anything, empty a folder, forward mail, or make or remove forwarding/redirect rules;
- download attachments;
- sign you in. If your session has expired, it stops with exit code 3 and you run `owa-mail login` yourself.

## Requirements

- macOS or Linux (Windows is not supported).
- Python 3.13 and [uv](https://docs.astral.sh/uv/) (uv installs Python 3.13 for you if needed).
- Google Chrome, or Playwright's bundled Chromium (one command to install, see step 3).
- A screen for the one-time sign-in (see "Running on a headless server" if your machine has none).

## Setup, step by step

1. Unzip (or clone) this folder somewhere permanent, for example `~/owa-mail`, and open a terminal in it.
   In the rest of this README `<repo>` means that folder.
2. Install the Python dependencies:
   ```
   uv sync
   ```
3. Only if you do **not** have Google Chrome installed (at `/opt/google/chrome/chrome` on Linux or in
   `/Applications` on macOS), download Playwright's Chromium:
   ```
   uv run playwright install chromium
   ```
4. Sign in once:
   ```
   bin/owa-mail login
   ```
   A browser window opens at Outlook web. Sign in as you normally would, including the MFA prompt, and answer
   **Yes** to "Stay signed in?" (that is what keeps the session alive for later runs). When your inbox has loaded,
   the window closes by itself and the command prints `{"ok": true}`. You have 10 minutes.
   This browser profile is separate from your everyday Chrome profile; it lives in
   `~/.local/share/owa-mail/browser-profile` unless you change `OWA_MAIL_PROFILE`.
5. Test it:
   ```
   bin/owa-mail folders
   ```
   You should get a JSON list of your mail folders. If you get `{"error": "signed_out"}` (exit 3), run step 4 again.

If your organization's Outlook web lives at `https://outlook.office.com/mail/` rather than
`https://outlook.cloud.microsoft/mail/`, set `OWA_MAIL_URL` (see Configuration) before step 4.

### Running on a headless server

Every command except `login` runs the browser headless (no window), so an agent on a server can use it. `login`
needs a screen once, on **the machine that will run owa-mail**: use a remote desktop, VNC, or `ssh -X` (X
forwarding) to that machine and run `bin/owa-mail login` there.

You generally cannot sign in on your Mac and copy the profile to a Linux server: Chrome encrypts cookies with a key
from the operating system's keychain, so a copied profile arrives signed out.

## Commands

Every command prints one JSON document on stdout. Run them as `<repo>/bin/owa-mail ...` (the launcher uses this
folder's uv environment, so it works from any directory).
```
owa-mail login                                     # visible browser; you sign in; -> {"ok": true}
owa-mail folders                                   # name, id, total, unread, parent
owa-mail list   [FILTERS] [--unread]               # newest first: id, from, subject, received, is_read, flagged,
                                                   #   has_attachments, preview, folder, to
owa-mail search QUERY [FILTERS]                    # QUERY = case-insensitive substring of subject or body; same fields
  FILTERS: [--folder inbox] [--all-folders] [--limit 25] [--offset 0] [--from TEXT] [--to TEXT]
           [--since YYYY-MM-DD] [--before YYYY-MM-DD]
owa-mail history ADDRESS [--since D] [--limit 500] # every message from OR to ADDRESS, all folders incl. Sent Items,
                                                   #   oldest first
owa-mail thread ID [--bodies] [--max-chars 20000]  # the message's whole conversation, all folders incl. Sent Items,
                                                   #   oldest first; --bodies adds plain-text bodies
owa-mail read ID... [--max-chars 20000]            # headers, plain-text body, attachments [{name, size}]; does not
                                                   #   change read state. One id -> one object; several ->
                                                   #   {"messages": [...]} (unknown ids carry "error")
owa-mail move ID... --to FOLDER                    # folder name (case-insensitive), well-known name (inbox, archive...) or id
owa-mail archive ID...
owa-mail flag ID...        |  owa-mail unflag ID...
owa-mail mark-read ID...   |  owa-mail mark-unread ID...
owa-mail delete ID...                              # soft delete: move to Deleted Items -> {batch_id, deleted, ids, ...}
owa-mail restore BATCH_ID | ID...                  # move back to the folder each came from
owa-mail draft --to ADDR... [--cc ADDR...] [--bcc ADDR...] --subject S --body-file F [--attach FILE...] [--inline-image JPG/PNG]
                                                   # 25 MB max per file; the image is shown after the body text
                                                   #   -> {draft_id[, attachments [{name, size}] read back]}
owa-mail reply ID --body-file F [--all]            # reply / reply-all draft quoting the original -> {draft_id}
owa-mail ask-send DRAFT_ID                         # Telegram preview to you -> {pending_id, telegram_message_id}
owa-mail approve-listener                          # foreground: carries out your Send / Don't send taps
owa-mail make-folder NAME [--parent inbox]
owa-mail rules list
owa-mail rules add --name N (--from ADDR... | --subject-contains TEXT...) --move-to FOLDER [--mark-read]
owa-mail rules delete NAME_OR_ID
```
- `--all-folders` = every mail folder (Inbox, Sent Items, Archive, Drafts, your own folders...) except Deleted
  Items and Junk Email; add `--folder "Deleted Items"` (or `junkemail`) to include one of those.
- `--from TEXT` matches the sender's address or display name (server-side). `--to TEXT` matches a To/Cc/Bcc address
  or name; Exchange cannot filter recipients, so owa-mail checks them itself (GetItem in batches). It is slower on
  big folders, and so is `history`.
- `--offset N` skips the N newest matches (paging: `--offset 25 --limit 25` is page 2).
- `rules add`: `--from` and `--subject-contains` may each be repeated (any of the words matches); give one kind,
  not both. Rules can only move (and optionally mark read). Rule `--from` matches the sender's address text.
- `make-folder` can only nest under an existing folder (the mailbox root cannot be addressed).
- Message ids are Exchange ImmutableIds, which stay the same when a message moves (so `delete`/`restore` keep ids).
- `draft` / `reply` bodies are plain-text files (UTF-8), turned into HTML the way Outlook web's composer does.
- Each command attaches to the browser profile if it is already running with remote debugging, otherwise starts it
  headless, under a run lock so two commands never start it at once. A run takes roughly 3-30 seconds, so put
  several ids into one command where you can.

## Configuration

All settings are environment variables. You only need to set the ones whose default does not suit you.

| Variable | What it is | Default |
|---|---|---|
| `OWA_MAIL_PROFILE` | Browser profile folder (cookies for your Outlook session live here) | `~/.local/share/owa-mail/browser-profile` |
| `OWA_MAIL_URL` | Outlook web mail URL. Must be `https://outlook.cloud.microsoft/...` or `https://outlook.office.com/...`; the only URL owa-mail ever calls is `/owa/service.svc` on that host | `https://outlook.cloud.microsoft/mail/` |
| `OWA_MAIL_TIMEZONE` | Windows time-zone id used for date filters (e.g. `Pacific Standard Time`, `GMT Standard Time`) | `Eastern Standard Time` |
| `OWA_MAIL_STATE_DIR` | Where `deleted.jsonl` (undo log for `delete`) and `pending/` (send approvals) are kept | `~/.local/state/owa-mail` |
| `OWA_MAIL_LOCK` | Run-lock file. Point it at another tool's lock if that tool uses the same browser profile | `<state dir>/run.lock` |
| `OWA_MAIL_CHROME` | Browser executable | Google Chrome at its usual Linux or macOS path if present, else Playwright's Chromium |
| `OWA_MAIL_TG_BOT_TOKEN` | Telegram bot token (optional, tap-to-send only) | none |
| `OWA_MAIL_TG_CHAT_ID` | Your numeric Telegram user id (optional, tap-to-send only) | none |

The two Telegram settings may instead go in `~/.config/owa-mail/env` as `KEY=VALUE` lines. A value in the
environment wins over the file. The token is read when needed and never printed, logged or stored anywhere else.

## Optional: tap-to-send with Telegram

Without this, an agent saves drafts and you send them from Outlook yourself. With it, the agent can run
`owa-mail ask-send DRAFT_ID`; you get a Telegram message with the draft and two buttons, and the mail is sent only
if you tap ✅ Send.

1. In Telegram, talk to **@BotFather**, send `/newbot`, and follow the prompts. It gives you a bot token like
   `123456789:AA...`. Use a **new bot just for owa-mail**: a bot token must not be polled by two programs at once,
   so do not reuse a bot that your agent (or anything else) already reads messages from.
2. Open a chat with your new bot and press **Start** (a bot cannot message you until you do).
3. Find your numeric Telegram user id: send the bot any message, then open
   `https://api.telegram.org/bot<TOKEN>/getUpdates` in a browser and look for `"from":{"id":123456789,...`.
   That number is your user id, and also the id of your private chat with the bot.
4. Save both settings:
   ```
   mkdir -p ~/.config/owa-mail
   printf 'OWA_MAIL_TG_BOT_TOKEN=%s\nOWA_MAIL_TG_CHAT_ID=%s\n' '<TOKEN>' '<YOUR ID>' > ~/.config/owa-mail/env
   chmod 600 ~/.config/owa-mail/env
   ```
5. Keep the listener running in the background. It must be running for a tap to do anything:
   - tmux: `tmux new -d -s owa-approve '<repo>/bin/owa-mail approve-listener'`
   - Linux, systemd user service (`~/.config/systemd/user/owa-approve.service`):
     ```
     [Service]
     ExecStart=<repo>/bin/owa-mail approve-listener
     Environment=PATH=%h/.local/bin:/usr/local/bin:/usr/bin:/bin
     Restart=on-failure
     [Install]
     WantedBy=default.target
     ```
     then `systemctl --user enable --now owa-approve`. (Adjust `PATH` so it finds `uv`.)
   - macOS: a launchd LaunchAgent in `~/Library/LaunchAgents/` whose `ProgramArguments` are
     `<repo>/bin/owa-mail` and `approve-listener`, with `KeepAlive` set and a `PATH` that finds `uv`.

   It logs one line per tap to stderr (the action and the outcome, never the token or the button's secret).

How a send works:
1. The agent saves a draft (`draft` or `reply`) and runs `ask-send DRAFT_ID`.
2. `ask-send` reads the draft back from Exchange (to, cc, bcc, subject, plain-text body, attachment names), hashes
   that content, stores `{draft_id, content_hash, sha256(nonce), created}` in `<state dir>/pending/<id>.json` (mode
   0600) and sends you one plain-text Telegram message: "Your agent wants to send this email:", the recipients,
   subject and body (cut at about 3300 characters), and two buttons, ✅ Send and ❌ Don't send. A random secret
   (nonce) exists only inside those buttons; it is never printed, logged or stored. Received (non-draft) items and
   drafts without recipients are refused. `ask-send` itself sends no mail.
3. You tap. The listener ignores the tap unless both the tapping user and the chat are `OWA_MAIL_TG_CHAT_ID`
   (anyone else sees "Not authorized"). It then checks the nonce, that this preview was not used before (single
   use), that it is less than 24 hours old, and, for Send, that the draft has not changed since the preview. Only
   then does it send the draft, with Outlook web's own "send a saved draft" call. It edits the Telegram message to
   `✅ Sent HH:MM`, `Not sent: <reason>` or `Discarded (draft kept in Drafts)` and removes the buttons.
   Taps made while the listener was stopped are handled when it starts again, with the same checks.

If your agent already has its own Telegram bot handler, it can call the hidden entry
`owa-mail _approved send|discard <pending_id> <nonce>` on your tap instead of running the listener (same checks;
prints `{ok, result}`). Do not run both for the same bot.

## Exit codes

- `0` ok
- `2` bad usage, a refused action (anything send-like or delete-like, a forwarding rule...), a missing or invalid
  setting, or the browser profile is open in another Chrome (during `login`)
- `3` signed out (`{"error": "signed_out"}`; owa-mail never tries to sign in), or `login` timed out
- `1` anything else (`{"error": "..."}`)

## Safety rules (enforced in code: `src/owa_mail/owa.py`, `mail.py`, `approve.py`)

- One hard-coded allowlist of Exchange actions: `FindFolder GetFolder FindItem GetItem MoveItem UpdateItem
  CreateFolder GetInboxRule NewInboxRule RemoveInboxRule CreateItem CreateAttachmentFromLocalFile`. Anything else
  (`SendItem`, `ForwardItem`, `DeleteItem` of any kind, `DeleteFolder`, `EmptyFolder`, ...) is refused with exit 2
  before any request is made. The only URL ever fetched is `/owa/service.svc` on the configured host, and sign-out
  redirects of a tab owa-mail opened are aborted.
- `UpdateItem` payloads are validated: only `IsRead` and `Flag.FlagStatus` may be set, with
  `MessageDisposition: SaveOnly` and `SuppressReadReceipts: true`. A send (`SendAndSaveCopy`) is refused here.
  An HTML `Body` may also be set, only on a draft the same `draft` run just created (to point the inline image at
  Exchange's ContentId).
- `CreateItem` payloads are validated: exactly one new message, reply or reply-all (no forward), only recipients,
  subject and body, `MessageDisposition: SaveOnly` and `SavedItemFolderId: drafts`; anything else exits 2.
  Attachments can only be added to the draft the same command just created.
- Sending has its own one-entry allowlist (`SEND_DRAFT_ACTIONS`) and validator, reachable only through
  `Session.send_approved_draft`, which only the approval path (listener or `_approved`) calls after the checks
  above. No public command sends.
- `delete` only moves to Deleted Items and appends `{batch_id, ts, message_id, original_folder_id}` per message to
  `<state dir>/deleted.jsonl` (0600; ids only, no subjects or bodies). `restore` moves messages back only if they
  are still in Deleted Items. Nothing is ever permanently deleted and no folder is emptied.
- `NewInboxRule` payloads are validated: only from-address or subject conditions, a move-to-folder action, and
  optionally mark-read. No forward, redirect, delete or reply rule can be built. `rules delete` refuses any rule
  that forwards or redirects mail.
- The sign-in token and other auth headers are copied from the page's own requests into memory for one command and
  handed back to the page's `fetch()`. They are never printed, logged or written to disk. Only `DevToolsActivePort`
  and `SingletonLock` are read from the profile folder. If the page is signed out, the command exits 3 and saves
  nothing.
- `login` is the only command that shows a window, and it never types anything for you.

## Limitations

- It uses Outlook web's internal, undocumented endpoints. Microsoft can change them at any time without notice,
  and owa-mail may break until it is updated.
- Your sign-in session expires eventually (how soon depends on your organization). Commands then exit 3; run
  `owa-mail login` again.
- One mailbox per browser profile. For a second mailbox, use a second `OWA_MAIL_PROFILE` (and its own
  `OWA_MAIL_STATE_DIR`).
- Tested only on a Microsoft 365 work/school mailbox at `outlook.cloud.microsoft`. `outlook.office.com` is accepted
  but less tested; personal outlook.com accounts are untested and not supported by the URL check.
- Your organization's IT and acceptable-use policies apply to how you access your mailbox. Read them; using this
  tool is your decision.

## Hooking it to your agent

Any agent that can run shell commands can use owa-mail (Claude Code, OpenClaw, a script of your own).
Each command prints one JSON document, and the exit code tells the agent what happened. Point your agent at
[SKILL.md](SKILL.md) in this folder: it explains the commands and the rules the agent should follow (draft first,
never send without asking, soft delete only, what to do on exit 3). Replace `<repo>` in it with the folder's real
path, or tell your agent where the folder is.

## Tests

```
uv run python -m unittest discover -s tests -v
```
The tests use made-up data only and never open a browser or touch the network.

Endpoint notes: [NOTES.md](NOTES.md).
