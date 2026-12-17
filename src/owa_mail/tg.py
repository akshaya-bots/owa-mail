"""Telegram Bot API calls for tap-to-send (ask-send, approve-listener). The bot token comes from config at call time
(OWA_MAIL_TG_BOT_TOKEN, environment or ~/.config/owa-mail/env) and is never printed, logged or stored (errors carry
the API's description only). Messages go only to OWA_MAIL_TG_CHAT_ID. Plain text, no parse mode."""
import json
import urllib.error
import urllib.request

from . import config


class TgError(RuntimeError):
    pass


def api(method, *, http_timeout=20, **params):
    """POST one Bot API method (JSON body). -> result. Raises TgError (never with the token in it)."""
    body = json.dumps({k: v for k, v in params.items() if v is not None}).encode()
    req = urllib.request.Request(f'https://api.telegram.org/bot{config.tg_token()}/{method}', data=body,
                                 headers={'Content-Type': 'application/json'})
    try:
        with urllib.request.urlopen(req, timeout=http_timeout) as r:
            out = json.loads(r.read())
    except urllib.error.HTTPError as exc:
        try:
            desc = json.loads(exc.read() or b'{}').get('description')
        except ValueError:
            desc = None
        raise TgError(f'{method}: HTTP {exc.code}' + (f': {desc}' if desc else '')) from None
    except (urllib.error.URLError, OSError, ValueError) as exc:
        raise TgError(f'{method}: {type(exc).__name__}') from None
    if not out.get('ok'):
        raise TgError(f"{method}: {out.get('description') or 'not ok'}")
    return out.get('result')


def send(chat_id, text, buttons):
    """-> message_id. buttons: [[(label, callback_data), ...], ...]."""
    res = api('sendMessage', chat_id=str(chat_id), text=text[:4096],
              link_preview_options={'is_disabled': True},
              reply_markup={'inline_keyboard': [[{'text': t, 'callback_data': d} for t, d in row]
                                                for row in buttons]})
    return (res or {}).get('message_id')
