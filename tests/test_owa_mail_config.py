"""Config defaults and overrides, and approve-listener. Fake values only: a fake home dir, a fake bot token, fake
Telegram updates (no network), example.com addresses."""
import io
import json
import os
import socket
import tempfile
import unittest
import urllib.error
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest import mock

from owa_mail import browser, cli, config, listener, owa

OWNER = 123456789
NONCE = '0123456789abcdef' * 2
PID = 'abcd1234'
FAKE_TOKEN = '987654:FAKE-test-token-not-real'


class _TmpHome(unittest.TestCase):
    """Each test runs with HOME = an empty temp dir and no other environment, so nothing real is read."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.home = Path(self.tmp.name)
        self.env = {'HOME': str(self.home)}
        patcher = mock.patch.dict(os.environ, self.env, clear=True)
        patcher.start()
        self.addCleanup(patcher.stop)

    def setenv(self, **kw):
        os.environ.update(kw)

    def write_env_file(self, text):
        d = self.home / '.config/owa-mail'
        d.mkdir(parents=True)
        (d / 'env').write_text(text)


class ConfigTests(_TmpHome):
    def test_defaults(self):
        self.assertEqual(config.profile(), self.home / '.local/share/owa-mail/browser-profile')
        self.assertEqual(config.mail_url(), 'https://outlook.cloud.microsoft/mail/')
        self.assertEqual(config.outlook_host(), 'outlook.cloud.microsoft')
        self.assertEqual(config.service_url('FindItem'),
                         'https://outlook.cloud.microsoft/owa/service.svc?action=FindItem&app=Mail')
        self.assertEqual(config.timezone(), 'Eastern Standard Time')
        self.assertEqual(config.state_dir(), self.home / '.local/state/owa-mail')
        self.assertEqual(config.lock_path(), self.home / '.local/state/owa-mail/run.lock')
        self.assertEqual(config.config_dir(), self.home / '.config/owa-mail')
        self.assertEqual(owa.header()['TimeZoneContext']['TimeZoneDefinition']['Id'], 'Eastern Standard Time')

    def test_chrome_default_is_system_chrome_else_bundled(self):
        fake = self.home / 'chrome'
        with mock.patch.object(config, 'SYSTEM_CHROMES', (str(self.home / 'missing'), str(fake))):
            self.assertIsNone(config.chrome())          # none found -> Playwright's Chromium
            fake.write_text('')
            self.assertEqual(config.chrome(), str(fake))
            self.setenv(OWA_MAIL_CHROME='/opt/example/browser')
            self.assertEqual(config.chrome(), '/opt/example/browser')

    def test_env_overrides(self):
        self.setenv(OWA_MAIL_PROFILE='~/profiles/mail', OWA_MAIL_TIMEZONE='Pacific Standard Time',
                    OWA_MAIL_STATE_DIR=str(self.home / 'state'))
        self.assertEqual(config.profile(), self.home / 'profiles/mail')
        self.assertEqual(config.timezone(), 'Pacific Standard Time')
        self.assertEqual(owa.header()['TimeZoneContext']['TimeZoneDefinition']['Id'], 'Pacific Standard Time')
        self.assertEqual(config.state_dir(), self.home / 'state')
        self.assertEqual(config.lock_path(), self.home / 'state/run.lock')     # follows the state dir
        self.setenv(OWA_MAIL_LOCK=str(self.home / 'shared/run.lock'))
        self.assertEqual(config.lock_path(), self.home / 'shared/run.lock')

    def test_outlook_office_com_host(self):
        self.setenv(OWA_MAIL_URL='https://outlook.office.com/mail/')
        self.assertEqual(config.outlook_host(), 'outlook.office.com')
        self.assertEqual(config.service_url('GetItem'),
                         'https://outlook.office.com/owa/service.svc?action=GetItem&app=Mail')

        class Req:
            headers = {'authorization': 'Bearer fake'}

            def __init__(self, url):
                self.url = url
        self.assertTrue(owa._is_auth_svc(Req('https://outlook.office.com/owa/service.svc?action=GetItem')))
        self.assertFalse(owa._is_auth_svc(Req('https://outlook.cloud.microsoft/owa/service.svc?action=GetItem')))

    def test_bad_url_refused(self):
        for url in ('http://outlook.office.com/mail/', 'https://mail.example.com/mail/',
                    'https://outlook.office.com.example.com/mail/'):
            self.setenv(OWA_MAIL_URL=url)
            with self.assertRaises(config.ConfigError):
                config.mail_url()
            buf = io.StringIO()
            with redirect_stdout(buf):
                self.assertEqual(cli.main(['folders']), 2)
            self.assertIn('OWA_MAIL_URL', buf.getvalue())

    def test_telegram_settings(self):
        with self.assertRaises(config.ConfigError):
            config.tg_token()
        with self.assertRaises(config.ConfigError):
            config.tg_chat_id()
        self.write_env_file(f'# comment\nOWA_MAIL_TG_BOT_TOKEN="{FAKE_TOKEN}"\nOWA_MAIL_TG_CHAT_ID={OWNER}\n')
        self.assertEqual(config.tg_token(), FAKE_TOKEN)
        self.assertEqual(config.tg_chat_id(), OWNER)
        self.setenv(OWA_MAIL_TG_CHAT_ID='42')                      # environment wins over the file
        self.assertEqual(config.tg_chat_id(), 42)
        self.setenv(OWA_MAIL_TG_CHAT_ID='@someone')
        with self.assertRaises(config.ConfigError):
            config.tg_chat_id()

    def test_ask_send_without_telegram_exits_2_before_any_browser(self):
        with mock.patch.object(owa, 'session', side_effect=AssertionError('no session may open')) as sess, \
                redirect_stdout(io.StringIO()) as buf:
            self.assertEqual(cli.main(['ask-send', 'D1']), 2)
        sess.assert_not_called()
        self.assertIn('OWA_MAIL_TG', buf.getvalue())

    def test_lock_owner_without_proc_does_not_crash(self):
        profile = self.home / 'profile'
        profile.mkdir()
        os.symlink(f'{socket.gethostname()}-{os.getpid()}', profile / 'SingletonLock')
        with mock.patch.object(browser, '_has_proc', return_value=False):
            self.assertIsNone(browser.lock_owner_pid(profile))
        self.assertIsNone(browser.lock_owner_pid(self.home / 'no-profile'))

    def test_help_lists_login_and_listener_not_approved(self):
        text = cli.build_parser().format_help()
        self.assertIn('login', text)
        self.assertIn('approve-listener', text)
        self.assertNotIn('_approved', text)


class FakeApi:
    def __init__(self):
        self.calls = []

    def __call__(self, method, **params):
        self.calls.append((method, params))
        return True

    def methods(self):
        return [m for m, _ in self.calls]


def tap(data, user_id=OWNER, chat_id=OWNER):
    return {'update_id': 7, 'callback_query': {'id': 'q1', 'data': data, 'from': {'id': user_id},
                                               'message': {'message_id': 55, 'chat': {'id': chat_id}}}}


class ListenerTests(unittest.TestCase):
    good = f'umail:s:{PID}:{NONCE}'

    def handle(self, update, result=None):
        api, logs = FakeApi(), []
        run = mock.Mock(return_value=result or {'ok': True, 'result': 'sent'})
        outcome = listener.handle_update(update, OWNER, api=api, run=run, log=logs.append)
        return outcome, api, run, logs

    def test_refuses_other_user(self):
        outcome, api, run, _ = self.handle(tap(self.good, user_id=111))
        self.assertEqual(outcome, 'unauthorized')
        self.assertEqual(api.calls, [('answerCallbackQuery', {'callback_query_id': 'q1', 'text': 'Not authorized'})])
        run.assert_not_called()

    def test_refuses_other_chat(self):
        outcome, api, run, _ = self.handle(tap(self.good, chat_id=-100123))
        self.assertEqual(outcome, 'unauthorized')
        self.assertEqual(api.methods(), ['answerCallbackQuery'])
        self.assertEqual(api.calls[0][1]['text'], 'Not authorized')
        run.assert_not_called()

    def test_ignores_non_umail_data(self):
        for update in (tap('other:s:abcd1234:' + 'a' * 32), tap('xumail:s'), {'update_id': 3},
                       {'update_id': 4, 'message': {'text': 'umail:s'}}, tap(None)):
            outcome, api, run, logs = self.handle(update)
            self.assertEqual((outcome, api.calls, logs), ('ignored', [], []))
            run.assert_not_called()

    def test_malformed_umail_data(self):
        for bad in ('umail:x:abcd1234:' + 'a' * 32, 'umail:s:abcd1234', 'umail:s:ABCD1234:' + 'a' * 32,
                    'umail:s:abcd1234:' + 'a' * 32 + ';rm'):
            outcome, api, run, _ = self.handle(tap(bad))
            self.assertEqual(outcome, 'unknown')
            self.assertEqual(api.calls[0][1]['text'], 'Unknown button')
            run.assert_not_called()

    def test_valid_taps_run_approved_and_edit_preview(self):
        outcome, api, run, _ = self.handle(tap(self.good))
        run.assert_called_once_with('send', PID, NONCE)
        self.assertEqual(outcome, 'sent')
        self.assertEqual(api.methods(), ['answerCallbackQuery', 'editMessageText'])
        edit = api.calls[1][1]
        self.assertTrue(edit['text'].startswith('✅ Sent '))
        self.assertEqual((edit['chat_id'], edit['message_id']), (OWNER, 55))
        self.assertNotIn('reply_markup', edit)                     # buttons removed
        outcome, api, _, _ = self.handle(tap(self.good), {'ok': False, 'result': 'changed since preview'})
        self.assertEqual((outcome, api.calls[1][1]['text']), ('refused', 'Not sent: changed since preview'))
        outcome, api, run, _ = self.handle(tap(f'umail:d:{PID}:{NONCE}'), {'ok': True, 'result': 'discarded'})
        run.assert_called_once_with('discard', PID, NONCE)
        self.assertEqual((outcome, api.calls[1][1]['text']), ('discarded', 'Discarded (draft kept in Drafts)'))

    def test_poll_tracks_offset_and_asks_for_callbacks_only(self):
        updates = [dict(tap('hello'), update_id=10), dict(tap('other'), update_id=11)]
        api = mock.Mock(return_value=updates)
        offset, ok = listener.poll_once(None, OWNER, api=api, log=lambda t: None)
        self.assertEqual((offset, ok), (12, True))
        method, = api.call_args.args
        kw = api.call_args.kwargs
        self.assertEqual((method, kw['offset'], kw['timeout'], kw['allowed_updates']),
                         ('getUpdates', None, 50, ['callback_query']))
        api = mock.Mock(side_effect=listener.tg.TgError('getUpdates: HTTP 409: Conflict'))
        self.assertEqual(listener.poll_once(12, OWNER, api=api, log=lambda t: None), (12, False))


class _Resp:
    def __init__(self, doc):
        self._body = json.dumps(doc).encode()

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False

    def read(self):
        return self._body


class ListenerSecretsTests(_TmpHome):
    """Plant a fake token and nonce, drive every failure path through the real tg.api (network faked), and check
    neither value shows up in anything printed."""

    def setUp(self):
        super().setUp()
        self.setenv(OWA_MAIL_TG_BOT_TOKEN=FAKE_TOKEN, OWA_MAIL_TG_CHAT_ID=str(OWNER),
                    OWA_MAIL_STATE_DIR=str(self.home / 'state'))

    def run_listener(self, urlopen, approved=None):
        out, err = io.StringIO(), io.StringIO()
        patches = [mock.patch('urllib.request.urlopen', side_effect=urlopen)]
        if approved is not None:
            patches.append(mock.patch.object(listener.approve, 'approved', side_effect=approved))
        with redirect_stdout(out), redirect_stderr(err):
            for p in patches:
                p.start()
            try:
                listener.poll_once(None, OWNER)
            finally:
                for p in patches:
                    p.stop()
        return out.getvalue() + err.getvalue()

    def assert_clean(self, text):
        self.assertTrue(text.strip(), 'expected some log output')
        for secret in (FAKE_TOKEN, FAKE_TOKEN.split(':')[1], NONCE):
            self.assertNotIn(secret, text)

    @staticmethod
    def _updates(*updates):
        return _Resp({'ok': True, 'result': list(updates)})

    def test_get_updates_failures(self):
        def http_error(req, timeout):
            raise urllib.error.HTTPError(req.full_url, 409, f'Conflict at {req.full_url}', {},
                                         io.BytesIO(b'{"ok":false,"description":"Conflict: other getUpdates"}'))

        def url_error(req, timeout):
            raise urllib.error.URLError(f'cannot reach {req.full_url}')

        def bad_json(req, timeout):
            resp = _Resp({})
            resp._body = b'{oops ' + req.full_url.encode()
            return resp
        for fn in (http_error, url_error, bad_json):
            self.assert_clean(self.run_listener(fn))

    def test_tap_failures(self):
        def net(req, timeout):
            if req.full_url.endswith('/getUpdates'):
                return self._updates(dict(tap(f'umail:s:{PID}:{NONCE}'), update_id=1),
                                     dict(tap(f'umail:d:{PID}:{NONCE}', user_id=111), update_id=2),
                                     dict(tap(f'umail:s:{PID}:{NONCE}', chat_id=-5), update_id=3),
                                     dict(tap(f'umail:s:{PID}:{NONCE}x'), update_id=4))
            raise urllib.error.URLError(f'cannot reach {req.full_url}')   # answer / edit fail too

        # approve.approved raising with the nonce and token in its message
        self.assert_clean(self.run_listener(net, approved=RuntimeError(f'boom {NONCE} {FAKE_TOKEN}')))
        self.assert_clean(self.run_listener(net, approved=owa.SignedOut()))
        # the real approve.approved: unknown pending id (nothing on disk)
        self.assert_clean(self.run_listener(net))

    def test_cli_without_settings_exits_2_without_secrets(self):
        os.environ.pop('OWA_MAIL_TG_CHAT_ID')
        buf = io.StringIO()
        with redirect_stdout(buf), redirect_stderr(buf):
            self.assertEqual(cli.main(['approve-listener']), 2)
        self.assertIn('OWA_MAIL_TG_CHAT_ID', buf.getvalue())
        self.assertNotIn(FAKE_TOKEN, buf.getvalue())


if __name__ == '__main__':
    unittest.main()
