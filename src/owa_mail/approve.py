"""Send approval: a draft is sent only after the human taps ✅ Send on a Telegram preview.

ask_send  reads the draft back, hashes its content, stores {draft_id, content_hash, sha256(nonce), created} in
          <state dir>/pending/<pid>.json (0600) and sends the preview to OWA_MAIL_TG_CHAT_ID with two buttons whose
          callback data carry the nonce. The nonce exists only in those buttons: never printed, logged or stored.
approved  (run by `owa-mail approve-listener` on a tap, or by the hidden CLI entry `_approved`) checks the nonce,
          single use, < 24 h; for send it re-reads the draft, refuses if the content changed, then sends it with
          owa.Session.send_approved_draft (the only send path in the tool)."""
import datetime
import hashlib
import hmac
import json
import os
import re
import secrets
from pathlib import Path

from . import config, mail, tg
from .owa import OwaError, Refused, SignedOut, _mailbox, header, response_items

MAX_AGE = datetime.timedelta(hours=24)
BODY_PREVIEW = 3300
TG_LIMIT = 4096
DRAFT_PROPS = ('ToRecipients', 'CcRecipients', 'BccRecipients', 'Subject', 'Body', 'Attachments', 'IsDraft')
_PID = re.compile(r'[0-9a-f]{8}')
_NONCE = re.compile(r'[0-9a-f]{32}')


def _now():
    return datetime.datetime.now(datetime.timezone.utc)


def _pending_dir():
    return config.state_dir() / 'pending'


def draft_content(s, draft_id):
    """(canonical content, ItemId{Id, ChangeKey}, is_draft) of a draft, read back from Exchange."""
    found, errors = mail.get_items(s, [draft_id], DRAFT_PROPS, body_type='Text')
    m = found.get(draft_id)
    if m is None:
        raise OwaError(f'draft not found ({errors.get(draft_id, "not found")})')
    content = {k: [_mailbox({'Mailbox': r}) for r in (m.get(p) or [])]
               for k, p in (('to', 'ToRecipients'), ('cc', 'CcRecipients'), ('bcc', 'BccRecipients'))}
    content.update({'subject': m.get('Subject') or '', 'body': mail._body_text(m),
                    'attachments': [a.get('Name') or '' for a in (m.get('Attachments') or [])]})
    return content, m.get('ItemId') or {}, bool(m.get('IsDraft'))


def content_hash(content):
    canon = json.dumps(content, sort_keys=True, ensure_ascii=False, separators=(',', ':'))
    return hashlib.sha256(canon.encode()).hexdigest()


def preview_text(content):
    head = 'Your agent wants to send this email:\n\n'
    head += f"To: {', '.join(content['to'])}\n"
    if content['cc']:
        head += f"Cc: {', '.join(content['cc'])}\n"
    if content['bcc']:
        head += f"Bcc: {', '.join(content['bcc'])}\n"
    head += f"Subject: {content['subject']}\n"
    if content['attachments']:
        head += f"Attachments: {', '.join(content['attachments'])}\n"
    head += '\n'
    body = content['body']
    room = max(200, min(BODY_PREVIEW, TG_LIMIT - len(head) - 40))
    if len(body) > room:
        body = body[:room] + f'\n[… {len(body) - room} more chars]'
    return head + body


def _write_new(path, doc):
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    try:
        os.write(fd, json.dumps(doc).encode())
    finally:
        os.close(fd)


def ask_send(s, draft_id, pending_dir=None, send=None):
    """Preview a draft on Telegram to OWA_MAIL_TG_CHAT_ID. -> {pending_id, telegram_message_id}. Sends no mail."""
    chat_id = config.tg_chat_id()
    pending_dir = Path(pending_dir or _pending_dir())
    content, _, is_draft = draft_content(s, draft_id)
    if not is_draft:
        raise Refused('that item is not a draft')
    if not (content['to'] or content['cc'] or content['bcc']):
        raise Refused('the draft has no recipients')
    nonce = secrets.token_hex(16)
    for _ in range(20):
        pid = secrets.token_hex(4)
        path = pending_dir / f'{pid}.json'
        if not path.exists() and not (pending_dir / f'{pid}.used.json').exists():
            break
    _write_new(path, {'draft_id': draft_id, 'content_hash': content_hash(content),
                      'nonce_sha256': hashlib.sha256(nonce.encode()).hexdigest(),
                      'created': _now().isoformat(timespec='seconds')})
    try:
        msg_id = (send or tg.send)(chat_id, preview_text(content), [[
            ('✅ Send', f'umail:s:{pid}:{nonce}'), ("❌ Don't send", f'umail:d:{pid}:{nonce}')]])
    except BaseException:
        path.unlink(missing_ok=True)
        raise
    return {'pending_id': pid, 'telegram_message_id': msg_id}


def send_payload(item_id):
    """Outlook web's own send of a saved draft (UpdateItem + SendAndSaveCopy), changing nothing in it."""
    return {'__type': 'UpdateItemJsonRequest:#Exchange', 'Header': header(), 'Body': {
        '__type': 'UpdateItemRequest:#Exchange',
        'ItemChanges': [{'__type': 'ItemChange:#Exchange',
                         'ItemId': {'__type': 'ItemId:#Exchange', 'Id': item_id.get('Id'),
                                    'ChangeKey': item_id.get('ChangeKey')},
                         'Updates': [{'__type': 'SetItemField:#Exchange',
                                      'Path': {'__type': 'PropertyUri:#Exchange', 'FieldURI': 'IsRead'},
                                      'Item': {'__type': 'Message:#Exchange', 'IsRead': True}}]}],
        'ConflictResolution': 'NeverOverwrite', 'MessageDisposition': 'SendAndSaveCopy',
        'SuppressReadReceipts': True, 'ComposeOperation': 'newMail'}}


def _no(reason):
    return {'ok': False, 'result': reason}


def approved(action, pid, nonce, pending_dir=None, session_factory=None, now=None):
    """The tap. -> {ok, result}. Never raises for a refusal; SignedOut propagates (exit 3)."""
    if action not in ('send', 'discard') or not _PID.fullmatch(pid or '') or not _NONCE.fullmatch(nonce or ''):
        return _no('malformed request')
    pending_dir = Path(pending_dir or _pending_dir())
    path, used = pending_dir / f'{pid}.json', pending_dir / f'{pid}.used.json'
    try:
        rec = json.loads(path.read_text())
    except FileNotFoundError:
        return _no('already used' if used.exists() else 'unknown request')
    except ValueError:
        return _no('unreadable request')
    if not hmac.compare_digest(hashlib.sha256(nonce.encode()).hexdigest(), str(rec.get('nonce_sha256'))):
        return _no('wrong nonce')
    try:
        os.rename(path, used)                 # single use: whoever renames first owns the tap
    except FileNotFoundError:
        return _no('already used')
    try:
        created = datetime.datetime.fromisoformat(rec['created'])
    except (KeyError, TypeError, ValueError):
        return _no('unreadable request')
    if (now or _now()) - created > MAX_AGE:
        return _no('expired (over 24 h old)')
    if action == 'discard':
        return {'ok': True, 'result': 'discarded (draft kept in Drafts)'}
    if session_factory is None:
        from .owa import session as session_factory
    try:
        with session_factory() as s:
            content, item_id, is_draft = draft_content(s, rec['draft_id'])
            if not is_draft:
                return _no('no longer a draft')
            if content_hash(content) != rec.get('content_hash'):
                return _no('changed since preview')
            try:
                response_items(s.send_approved_draft('UpdateItem', send_payload(item_id)))
            except OwaError as exc:
                if 'IrresolvableConflict' in str(exc):
                    return _no('changed since preview')
                raise
    except SignedOut:
        raise
    except (OwaError, Refused) as exc:
        return _no(str(exc)[:200] or type(exc).__name__)
    return {'ok': True, 'result': 'sent'}
