---
name: owa-mail
description: Read, search, sort and draft the human's Microsoft 365 mail through Outlook web with <repo>/bin/owa-mail (no send command; the human approves every send).
---

# owa-mail

The human's Microsoft 365 tenant may block Graph, IMAP and OAuth apps, so `owa-mail` calls Outlook web's own
`service.svc` actions inside their signed-in browser profile. Use it instead of clicking through Outlook web, and
instead of trying Graph or IMAP. Run it as `<repo>/bin/owa-mail COMMAND ...`. Every command prints one JSON
document on stdout. The full command list is in `<repo>/README.md` ("Commands"); `<repo>/bin/owa-mail --help`
and `<repo>/bin/owa-mail COMMAND --help` show the flags.

## Reading
- `folders`; `list [--folder F] [--unread] [--limit N] [--offset N] [--from TEXT] [--to TEXT] [--since D]
  [--before D] [--all-folders]`; `search QUERY` (same filters); `read ID...`.
- `read` lists each attachment's name and size but not its bytes; no command downloads attachments.
- For "what's my history with X" use `history ADDRESS`; for one conversation use `thread ID [--bodies]`.
- `--from` matches the sender's address or name. `--to` and `history` filter recipients client-side, so they are
  slower.

## Exit codes
- `0` ok, `2` usage error or refused action, `3` signed out, `1` anything else.
- Exit 3 means the Outlook web session lapsed. Ask the human to run `<repo>/bin/owa-mail login` (it opens a browser
  window they sign in to), then rerun the same command. A signed-out run saves nothing. Never try to sign in
  yourself and never ask for their password.

## Sending (only on the human's tap)
- The CLI has no send command. You can only save a draft or reply and then run `ask-send DRAFT_ID`. The human gets
  a Telegram preview and taps Send.
- Never run `ask-send` unless the human asked for that specific email to be sent (draft first, then `ask-send`).
- Never call `_approved` yourself; it is for the human's tap only.
- After the human says they tapped, confirm with `list --folder sentitems --limit 3`.
- Editing a draft after `ask-send` makes the tap refuse ("changed since preview"); run `ask-send` again.
- If `ask-send` exits 2 because Telegram is not set up (`OWA_MAIL_TG_...` is not set), tell the human the draft is
  in their Drafts folder so they can send it from Outlook.

## Drafting
- `draft --to ADDR... [--cc ...] [--bcc ...] --subject S --body-file FILE [--attach FILE...] [--inline-image IMG]`.
  The body is a plain-text UTF-8 file.
- `draft` returns only a `draft_id`; confirm with `search "<exact subject>" --folder drafts` before reporting it.
- Take a recipient's address from a source you checked (a message they sent, their own page); never type a guessed
  address. A draft to a wrong address saves without any error.
- Answer an existing thread with `reply ID --body-file FILE [--all]`, not a new `draft`, so the subject and thread
  stay together.

## Deleting and sorting
- `delete` is soft only (to Deleted Items, logged so it can be undone); `restore BATCH_ID` undoes it. Delete only
  what the human asked to delete. Prefer `archive` for mail they may want later. Report the `batch_id` so they can
  undo.
- Ask the human before bulk moves or marks (`move`, `archive`, `mark-read`, `flag`...) on their mail unless they
  asked for them.
- `make-folder NAME --parent FOLDER` can only nest under an existing folder (the root is not addressable).
- `rules add --name N (--from TEXT... | --subject-contains TEXT...) --move-to FOLDER [--mark-read]`: `--from` in
  rules means "sender address contains". Rules can only move mail; forwarding rules cannot be made or deleted.

## Speed
Each command attaches to (or starts) the browser profile under a run lock; a run takes about 3-30 s. Batch ids into
one command where possible (`read ID1 ID2 ...`, `archive ID1 ID2 ...`).
