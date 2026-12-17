"""`owa-mail approve-listener`: catches the Telegram button taps on ask-send previews, with no other bot framework.

Long-polls getUpdates (callback queries only) with OWA_MAIL_TG_BOT_TOKEN. For callback data starting `umail:` it
answers only when BOTH the tapping user id and the chat id equal OWA_MAIL_TG_CHAT_ID (anyone else gets "Not
authorized"), runs approve.approved (nonce, single use, 24 h and unchanged-content checks all live there), answers
the tap and edits the preview to the outcome, removing the buttons. Other callback data is ignored. Neither the
nonce nor the token is ever printed or logged: log lines carry the action and the outcome only."""
import re
import sys
import time

from . import approve, config, tg
from .owa import SignedOut

POLL_TIMEOUT_S = 50
RETRY_S = 5
_PREFIX = re.compile(r'^umail:')
_DATA = re.compile(r'umail:([sd]):([0-9a-f]{8}):([0-9a-f]{32})')


def _log(text):
    print(f"{time.strftime('%Y-%m-%d %H:%M:%S')} {text}", file=sys.stderr, flush=True)


def authorized(user_id, chat_id, owner):
    return str(user_id) == str(owner) and str(chat_id) == str(owner)


def parse(data):
    """'umail:s|d:<pid>:<nonce>' -> ('send'|'discard', pid, nonce), anything else -> None."""
    m = _DATA.fullmatch(str(data or ''))
    if not m:
        return None
    return ('send' if m.group(1) == 's' else 'discard'), m.group(2), m.group(3)


def run_approved(action, pid, nonce):
    """approve.approved, in process. -> {ok, result}; never raises, never puts an exception's text in the result."""
    try:
        doc = approve.approved(action, pid, nonce)
    except SignedOut:
        return {'ok': False, 'result': 'signed out (run owa-mail login)'}
    except Exception as exc:            # noqa: BLE001
        return {'ok': False, 'result': type(exc).__name__}
    return {'ok': bool(doc.get('ok')), 'result': str(doc.get('result') or '')}


def outcome_text(action, res):
    if res.get('ok'):
        return f"✅ Sent {time.strftime('%H:%M')}" if action == 'send' else 'Discarded (draft kept in Drafts)'
    return f"Not sent: {res.get('result') or 'unknown error'}"


def _call(api, log, method, **params):
    try:
        api(method, **params)
    except Exception as exc:            # noqa: BLE001 - TgError text never holds the token; others: type only
        log(f'{method} failed: {exc}' if isinstance(exc, tg.TgError) else f'{method} failed: {type(exc).__name__}')


def handle_update(update, owner, api=tg.api, run=run_approved, log=_log):
    """One getUpdates entry. -> 'ignored' | 'unauthorized' | 'unknown' | 'sent' | 'discarded' | 'refused'."""
    q = (update or {}).get('callback_query')
    data = (q or {}).get('data')
    if not isinstance(data, str) or not _PREFIX.match(data):
        return 'ignored'
    qid = q.get('id')
    msg = q.get('message') or {}
    chat_id = (msg.get('chat') or {}).get('id')
    if not authorized((q.get('from') or {}).get('id'), chat_id, owner):
        log('tap refused: not from the configured user and chat')
        _call(api, log, 'answerCallbackQuery', callback_query_id=qid, text='Not authorized')
        return 'unauthorized'
    parsed = parse(data)
    if parsed is None:
        log('tap refused: malformed button data')
        _call(api, log, 'answerCallbackQuery', callback_query_id=qid, text='Unknown button')
        return 'unknown'
    action = parsed[0]
    res = run(*parsed)
    text = outcome_text(action, res)
    log(f"tap {action}: {'ok' if res.get('ok') else 'refused'} ({res.get('result')})")
    _call(api, log, 'answerCallbackQuery', callback_query_id=qid, text=text[:190])
    if msg.get('message_id') is not None:   # no reply_markup: the buttons go away
        _call(api, log, 'editMessageText', chat_id=chat_id, message_id=msg['message_id'], text=text)
    if not res.get('ok'):
        return 'refused'
    return 'sent' if action == 'send' else 'discarded'


def poll_once(offset, owner, api=tg.api, run=run_approved, log=_log, timeout=POLL_TIMEOUT_S):
    """One getUpdates long poll and its taps. -> (next offset, ok). ok=False means the poll itself failed."""
    try:
        updates = api('getUpdates', offset=offset, timeout=timeout, allowed_updates=['callback_query'],
                      http_timeout=timeout + 15)
    except Exception as exc:            # noqa: BLE001
        log(f'getUpdates failed: {exc}' if isinstance(exc, tg.TgError) else f'getUpdates failed: {type(exc).__name__}')
        return offset, False
    for u in updates or []:
        if isinstance(u, dict) and isinstance(u.get('update_id'), int):
            offset = u['update_id'] + 1      # advance first: a tap is handled at most once
        try:
            handle_update(u, owner, api, run, log)
        except Exception as exc:        # noqa: BLE001
            log(f'tap failed: {type(exc).__name__}')
    return offset, True


def listen():
    """Foreground loop until Ctrl-C. Settings are checked before the first poll (ConfigError -> exit 2)."""
    config.tg_token()
    owner = config.tg_chat_id()
    _log('approve-listener: waiting for Send / Don\'t send taps (Ctrl-C to stop)')
    offset = None
    while True:
        offset, ok = poll_once(offset, owner)
        if not ok:
            time.sleep(RETRY_S)
