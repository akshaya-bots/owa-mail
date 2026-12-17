"""Every personal or host-specific setting, read from environment variables (with generic defaults) at call time.

OWA_MAIL_PROFILE   Chrome user-data dir            ~/.local/share/owa-mail/browser-profile
OWA_MAIL_URL       Outlook web mail URL            https://outlook.cloud.microsoft/mail/
OWA_MAIL_TIMEZONE  Windows time-zone id            Eastern Standard Time
OWA_MAIL_STATE_DIR deleted.jsonl, pending/         ~/.local/state/owa-mail
OWA_MAIL_LOCK      run-lock file                   <state dir>/run.lock
OWA_MAIL_CHROME    browser executable              system Google Chrome if found, else Playwright's Chromium
OWA_MAIL_TG_BOT_TOKEN, OWA_MAIL_TG_CHAT_ID (optional, tap-to-send): environment, else ~/.config/owa-mail/env.
The bot token is never printed, logged or stored; errors name the variable only."""
import os
import re
from pathlib import Path
from urllib.parse import urlsplit

DEFAULT_URL = 'https://outlook.cloud.microsoft/mail/'
OUTLOOK_HOSTS = ('outlook.cloud.microsoft', 'outlook.office.com')
DEFAULT_TIMEZONE = 'Eastern Standard Time'
SYSTEM_CHROMES = ('/opt/google/chrome/chrome',                                       # Linux
                  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome')    # macOS


class ConfigError(Exception):
    """A setting is missing or invalid (exit 2)."""


def _env(name):
    value = os.environ.get(name, '').strip()
    return value or None


def _path(name, default):
    return Path(_env(name) or default).expanduser()


def profile():
    return _path('OWA_MAIL_PROFILE', Path.home() / '.local/share/owa-mail/browser-profile')


def mail_url():
    url = _env('OWA_MAIL_URL') or DEFAULT_URL
    parts = urlsplit(url)
    if parts.scheme != 'https' or (parts.hostname or '') not in OUTLOOK_HOSTS:
        raise ConfigError(f'OWA_MAIL_URL must be an https URL on {" or ".join(OUTLOOK_HOSTS)}')
    return url


def outlook_host():
    """The mail host, taken from OWA_MAIL_URL; the only host a service.svc request may go to."""
    return urlsplit(mail_url()).hostname


def service_url(action):
    return f'https://{outlook_host()}/owa/service.svc?action={action}&app=Mail'


def timezone():
    return _env('OWA_MAIL_TIMEZONE') or DEFAULT_TIMEZONE


def state_dir():
    return _path('OWA_MAIL_STATE_DIR', Path.home() / '.local/state/owa-mail')


def lock_path():
    return _path('OWA_MAIL_LOCK', state_dir() / 'run.lock')


def chrome():
    """Browser executable, or None for Playwright's bundled Chromium."""
    exe = _env('OWA_MAIL_CHROME')
    if exe:
        return exe
    return next((p for p in SYSTEM_CHROMES if os.path.isfile(p)), None)


def config_dir():
    return Path.home() / '.config/owa-mail'


def _from_env_file(name):
    try:
        lines = (config_dir() / 'env').read_text().splitlines()
    except OSError:
        return None
    for line in lines:
        key, sep, value = line.partition('=')
        if sep and key.strip() == name:
            value = value.strip().strip('"').strip("'")
            return value or None
    return None


def setting(name):
    """A Telegram setting from the environment, else from ~/.config/owa-mail/env, else None."""
    return _env(name) or _from_env_file(name)


def tg_token():
    tok = setting('OWA_MAIL_TG_BOT_TOKEN')
    if not tok:
        raise ConfigError('OWA_MAIL_TG_BOT_TOKEN is not set (Telegram tap-to-send is not set up)')
    return tok


def tg_chat_id():
    """Your numeric Telegram user id (= your private chat with the bot)."""
    chat = setting('OWA_MAIL_TG_CHAT_ID')
    if not chat:
        raise ConfigError('OWA_MAIL_TG_CHAT_ID is not set (Telegram tap-to-send is not set up)')
    if not re.fullmatch(r'\d+', chat):
        raise ConfigError('OWA_MAIL_TG_CHAT_ID must be your numeric Telegram user id')
    return int(chat)
