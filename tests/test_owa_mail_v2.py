"""v2 unit tests: no public send command, the _approved checks, CreateItem SaveOnly, soft delete / restore.
Fake mailbox and fake Telegram only: no real mail, no auth values, no message sent."""
import base64
import datetime
import io
import json
import os
import re
import stat
import tempfile
import unittest
from contextlib import contextmanager, redirect_stdout
from pathlib import Path
from unittest import mock

from owa_mail import approve, cli, mail, owa

FAKE_CHAT_ID = '123456789'
FOLDERS = {'F-inbox': ('Inbox', 'inbox'), 'F-sent': ('Sent Items', 'sentitems'),
           'F-trash': ('Deleted Items', 'deleteditems'), 'F-drafts': ('Drafts', 'drafts'),
           'F-club': ('Club Aps', None)}


def _ok(items):
    return {'Body': {'ResponseMessages': {'Items': items}}}


class FakeMailbox:
    """A tiny Exchange: every request first goes through owa.check_request, like the real Session."""

    def __init__(self, items):
        self.items = items            # id -> dict(folder=..., change_key=..., **props)
        self.sent = []                # (action, payload) for every allowed call
        self.drafts_sent = []
        self.created = set()          # ids CreateItem returned, as the real Session tracks them

    def call(self, action, payload, parent_id=None):
        owa.check_request(action, payload, parent_id, self.created)
        self.sent.append((action, payload))
        body = payload.get('Body') or {}
        if action == 'FindFolder':
            return _ok([{'ResponseClass': 'Success', 'RootFolder': {
                'ParentFolder': {'FolderId': {'Id': 'root'}},
                'Folders': [{'FolderId': {'Id': fid}, 'DisplayName': name, 'DistinguishedFolderId': dist,
                             'FolderClass': 'IPF.Note',
                             'ExtendedProperty': [{'ExtendedFieldURI': {'PropertyTag': '0x65E0'},
                                                   'Value': 'SK-' + fid}]}
                            for fid, (name, dist) in FOLDERS.items()]}}])
        if action == 'GetItem':
            out = []
            for ref in body['ItemIds']:
                it = self.items.get(ref['Id'])
                if it is None:
                    out.append({'ResponseClass': 'Error', 'ResponseCode': 'ErrorItemNotFound'})
                    continue
                m = {k: v for k, v in it.items() if k not in ('folder', 'change_key')}
                m['ItemId'] = {'Id': ref['Id'], 'ChangeKey': it.get('change_key', 'ck1')}
                m['ExtendedProperty'] = [{'ExtendedFieldURI': {'PropertyTag': '0x65E1'}, 'Value': 'SK-' + it['folder']}]
                out.append({'ResponseClass': 'Success', 'Items': [m]})
            return _ok(out)
        if action == 'MoveItem':
            target = body['ToFolderId']['BaseFolderId']['Id']
            for ref in body['ItemIds']:
                self.items[ref['Id']]['folder'] = target
            return _ok([{'ResponseClass': 'Success', 'Items': [{'ItemId': ref}]} for ref in body['ItemIds']])
        if action == 'CreateItem':
            self.created.add('NEW-DRAFT')
            self.items['NEW-DRAFT'] = {'folder': 'F-drafts', 'IsDraft': True, 'Attachments': []}
            return _ok([{'ResponseClass': 'Success', 'Items': [{'ItemId': {'Id': 'NEW-DRAFT'}}]}])
        if action == 'CreateAttachmentFromLocalFile':
            out = []
            for a in body['Attachments']:   # like Exchange: an inline attachment gets the server's own ContentId
                cid = 'server-cid-0001' if a.get('IsInline') else None
                self.items[body['ParentItemId']['Id']]['Attachments'].append(
                    {'Name': a['Name'], 'Size': len(base64.b64decode(a['Content'])), 'ContentId': cid})
                out.append({'AttachmentId': {'Id': 'A1'}, 'ContentId': cid})
            return _ok([{'ResponseClass': 'Success', 'Attachments': out}])
        if action == 'UpdateItem':
            for ch in body['ItemChanges']:
                for upd in ch['Updates']:
                    self.items[ch['ItemId']['Id']].update(
                        {k: v for k, v in upd['Item'].items() if k != '__type'})
            return _ok([{'ResponseClass': 'Success'}])
        raise AssertionError(f'unexpected action {action}')

    def send_approved_draft(self, action, payload):
        owa.validate_send_draft(payload)
        self.drafts_sent.append((action, payload))
        return _ok([{'ResponseClass': 'Success'}])


def draft_item(**over):
    d = {'folder': 'F-drafts', 'IsDraft': True, 'Subject': 'Lunch?',
         'ToRecipients': [{'Name': 'Sample Friend', 'EmailAddress': 'friend@example.com'}],
         'Body': {'BodyType': 'Text', 'Value': 'Sample body text.'}}
    d.update(over)
    return d


class NoSendTests(unittest.TestCase):
    def test_cli_exposes_no_public_send_command(self):
        p = cli.build_parser()
        sub = next(a for a in p._actions if a.dest == 'cmd')
        cmds = set(sub.choices)
        self.assertFalse({c for c in cmds if 'send' in c} - {'ask-send'})
        self.assertFalse(cmds & {'forward', '_approved', 'send', 'submit'})
        self.assertNotIn('_approved', p.format_help())
        # the send shape and the EWS send actions are refused on every normal path
        send = approve.send_payload({'Id': 'x', 'ChangeKey': 'ck'})
        with self.assertRaises(owa.Refused):
            owa.check_request('UpdateItem', send)
        for action in ('SendItem', 'ForwardItem'):
            with self.assertRaises(owa.Refused):
                owa.check_request(action, {'Body': {}})
        owa.validate_send_draft(send)                 # ...and accepted only by the separate send validator

    def test_create_item_only_save_only_drafts(self):
        s = FakeMailbox({})
        self.assertEqual(mail.create_draft(s, ['a@example.com'], [], [], 'Hi', 'Body')['draft_id'], 'NEW-DRAFT')
        good = s.sent[-1][1]
        self.assertEqual(good['Body']['MessageDisposition'], 'SaveOnly')
        owa.check_request('CreateItem', good)
        for disp in ('SendAndSaveCopy', 'SendOnly', None):
            bad = json.loads(json.dumps(good))
            bad['Body']['MessageDisposition'] = disp
            with self.assertRaises(owa.Refused):
                owa.check_request('CreateItem', bad)
        fwd = json.loads(json.dumps(good))
        fwd['Body']['Items'] = [{'__type': 'ForwardItem:#Exchange', 'ReferenceItemId': {'Id': 'x'}}]
        elsewhere = json.loads(json.dumps(good))
        elsewhere['Body']['SavedItemFolderId']['BaseFolderId']['Id'] = 'sentitems'
        for bad in (fwd, elsewhere):
            with self.assertRaises(owa.Refused):
                owa.check_request('CreateItem', bad)
        # a refused CreateItem exits 2
        self.assertEqual(cli.exit_code_for(owa.Refused('x'))[0], 2)


class AttachmentTests(unittest.TestCase):
    """Fake files only (made-up bytes), fake mailbox."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        d = Path(self.tmp.name)
        self.stl, self.png = d / 'part.stl', d / 'render.png'
        self.stl.write_bytes(b'solid fake\nendsolid fake\n' * 40)
        self.png.write_bytes(b'\x89PNG\r\n\x1a\nfake image bytes')

    def tearDown(self):
        self.tmp.cleanup()

    def _draft(self):
        s = FakeMailbox({})
        files = mail.load_files([str(self.stl)], str(self.png))
        return s, files, mail.create_draft(s, ['a@example.com'], [], [], 'Parts', 'See attached.', files)

    def test_draft_with_attachment_and_inline_image(self):
        s, files, out = self._draft()
        self.assertEqual(out['draft_id'], 'NEW-DRAFT')
        self.assertEqual(out['attachments'], [{'name': 'part.stl', 'size': self.stl.stat().st_size},
                                              {'name': 'render.png', 'size': self.png.stat().st_size}])
        self.assertEqual([a for a, _ in s.sent], ['CreateItem', 'CreateAttachmentFromLocalFile',
                                                  'CreateAttachmentFromLocalFile', 'UpdateItem', 'GetItem'])
        inline = s.sent[2][1]['Body']['Attachments'][0]
        self.assertEqual((inline['IsInline'], inline['ContentType']), (True, 'image/png'))
        self.assertTrue(s.sent[2][1]['Body']['IncludeContentIdInResponse'])
        self.assertFalse(s.sent[1][1]['Body']['Attachments'][0]['IsInline'])
        self.assertEqual(s.sent[0][1]['Body']['MessageDisposition'], 'SaveOnly')
        # the saved body's img points at the ContentId Exchange stored, not the one we proposed
        saved = s.items['NEW-DRAFT']
        stored_cid = next(a['ContentId'] for a in saved['Attachments'] if a['ContentId'])
        self.assertNotEqual(stored_cid, files[1]['cid'])
        html_body = saved['Body']['Value']
        self.assertEqual(re.findall(r'<img[^>]*src="cid:([^"]+)"', html_body), [stored_cid])
        self.assertLess(html_body.index('See attached.'), html_body.index('cid:'))   # image after the text
        upd = s.sent[3][1]['Body']
        self.assertEqual((upd['MessageDisposition'], upd['ItemChanges'][0]['ItemId']['Id']), ('SaveOnly', 'NEW-DRAFT'))

    def test_update_item_body_only_on_draft_created_this_run(self):
        s, _, _ = self._draft()
        good = s.sent[3][1]
        owa.check_request('UpdateItem', good, created_ids={'NEW-DRAFT'})
        for created in (set(), {'OTHER'}):           # an id not created in this run (e.g. any received mail)
            with self.assertRaises(owa.Refused):
                owa.check_request('UpdateItem', good, created_ids=created)
        with self.assertRaises(owa.Refused):
            owa.check_request('UpdateItem', good)

        def variant(fn):
            p = json.loads(json.dumps(good))
            fn(p['Body'], p['Body']['ItemChanges'][0]['Updates'][0]['Item'])
            return p
        bad = [variant(lambda b, i: b.update({'MessageDisposition': 'SendAndSaveCopy'})),
               variant(lambda b, i: b.update({'MessageDisposition': 'SendOnly'})),
               variant(lambda b, i: i['Body'].update({'BodyType': 'Text'})),
               variant(lambda b, i: i.update({'Subject': 'changed'})),
               variant(lambda b, i: i['Body'].update({'Extra': 1}))]
        for p in bad:
            with self.assertRaises(owa.Refused):
                owa.check_request('UpdateItem', p, created_ids={'NEW-DRAFT'})
        # a real Session refuses a Body update on a draft it did not create, before any request
        from test_owa_mail import FakePage
        page = FakePage()
        with self.assertRaises(owa.Refused):
            owa.Session(page, {}).call('UpdateItem', good)
        self.assertEqual(page.calls, 0)

    def test_create_attachment_validator(self):
        s, _, _ = self._draft()
        good = s.sent[1][1]
        owa.check_request('CreateAttachmentFromLocalFile', good, 'NEW-DRAFT', {'NEW-DRAFT'})

        def variant(fn):
            p = json.loads(json.dumps(good))
            fn(p['Body'], p['Body']['Attachments'][0])
            return p
        bad = [variant(lambda b, a: a.update({'__type': 'ItemAttachment:#Exchange', 'Item': {}})),
               variant(lambda b, a: a.update({'__type': 'ItemAttachment:#Exchange'})),
               variant(lambda b, a: a.update({'__type': 'ReferenceAttachment:#Exchange'})),
               variant(lambda b, a: a.update({'AttachmentOriginalUrl': 'https://example.com/x'})),
               variant(lambda b, a: a.update({'IsContactPhoto': False})),
               variant(lambda b, a: b.update({'MessageDisposition': 'SendAndSaveCopy'})),
               variant(lambda b, a: b.update({'ParentItemId': {'__type': 'ItemId:#Exchange', 'Id': 'OTHER'}})),
               variant(lambda b, a: b.update({'Attachments': []}))]
        for p in bad:
            with self.assertRaises(owa.Refused):
                owa.check_request('CreateAttachmentFromLocalFile', p, 'NEW-DRAFT', {'NEW-DRAFT'})
        # the parent must be an id CreateItem returned in this run, passed explicitly
        for parent, created in ((None, {'NEW-DRAFT'}), ('NEW-DRAFT', set()), ('OTHER', {'OTHER'})):
            with self.assertRaises(owa.Refused):
                owa.check_request('CreateAttachmentFromLocalFile', good, parent, created)
        # a real Session refuses an attachment to a draft it did not create, before any request
        from test_owa_mail import FakePage
        page = FakePage()
        with self.assertRaises(owa.Refused):
            owa.Session(page, {}).call('CreateAttachmentFromLocalFile', good, parent_id='NEW-DRAFT')
        self.assertEqual(page.calls, 0)

    def test_missing_oversize_and_non_image_files_refused_before_any_request(self):
        big = Path(self.tmp.name) / 'big.stl'
        with open(big, 'wb') as f:
            f.truncate(mail.MAX_ATTACHMENT_BYTES + 1)          # sparse file, no real data
        txt = Path(self.tmp.name) / 'notes.txt'
        txt.write_text('x')
        for attach, inline in (([str(Path(self.tmp.name) / 'missing.stl')], None), ([str(big)], None),
                               ([], str(big.with_suffix('.png'))), ([], str(txt)), ([self.tmp.name], None)):
            with self.assertRaises(mail.UsageError):
                mail.load_files(attach, inline)
        body = Path(self.tmp.name) / 'body.txt'
        body.write_text('hi')
        with mock.patch.object(owa, 'session', side_effect=AssertionError('no session may open')) as sess, \
                redirect_stdout(io.StringIO()) as buf:
            code = cli.main(['draft', '--to', 'a@example.com', '--subject', 'x', '--body-file', str(body),
                             '--attach', str(big)])
        self.assertEqual(code, 2)
        self.assertIn('over 25 MB', buf.getvalue())
        sess.assert_not_called()


class ApprovedTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name) / 'pending'
        self.box = FakeMailbox({'D1': draft_item()})
        self.tg = []
        env = mock.patch.dict(os.environ, {'OWA_MAIL_TG_CHAT_ID': FAKE_CHAT_ID})
        env.start()
        self.addCleanup(env.stop)

    def tearDown(self):
        self.tmp.cleanup()

    def _fake_send(self, chat_id, text, buttons):
        self.tg.append((chat_id, text, buttons))
        return 4242

    def ask(self):
        out = approve.ask_send(self.box, 'D1', pending_dir=self.dir, send=self._fake_send)
        data = self.tg[-1][2][0][0][1]
        _, _, pid, nonce = data.split(':')
        self.assertEqual(out, {'pending_id': pid, 'telegram_message_id': 4242})
        self.assertNotIn(nonce, json.dumps(out))
        self.assertNotIn(nonce, (self.dir / f'{pid}.json').read_text())
        self.assertEqual(stat.S_IMODE(os.stat(self.dir / f'{pid}.json').st_mode), 0o600)
        return pid, nonce

    def approved(self, action, pid, nonce, **kw):
        @contextmanager
        def factory():
            yield self.box
        return approve.approved(action, pid, nonce, pending_dir=self.dir, session_factory=factory, **kw)

    def test_preview_message(self):
        self.ask()
        chat, text, buttons = self.tg[-1]
        self.assertEqual(chat, int(FAKE_CHAT_ID))
        self.assertTrue(text.startswith('Your agent wants to send this email:'))
        self.assertIn('Subject: Lunch?', text)
        self.assertEqual([b[0] for b in buttons[0]], ['✅ Send', "❌ Don't send"])
        self.assertTrue(buttons[0][1][1].startswith('umail:d:'))
        long = approve.preview_text({'to': ['a'], 'cc': [], 'bcc': [], 'subject': 's', 'attachments': [],
                                     'body': 'x' * 5000})
        self.assertIn('[… 1700 more chars]', long)

    def test_wrong_nonce_then_send_then_reuse(self):
        pid, nonce = self.ask()
        self.assertEqual(self.approved('send', pid, '0' * 32), {'ok': False, 'result': 'wrong nonce'})
        self.assertEqual(self.box.drafts_sent, [])
        self.assertEqual(self.approved('send', pid, nonce), {'ok': True, 'result': 'sent'})
        self.assertEqual(len(self.box.drafts_sent), 1)
        self.assertEqual(self.approved('send', pid, nonce), {'ok': False, 'result': 'already used'})
        self.assertEqual(self.approved('discard', pid, nonce), {'ok': False, 'result': 'already used'})
        self.assertEqual(len(self.box.drafts_sent), 1)

    def test_expired(self):
        pid, nonce = self.ask()
        later = datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=25)
        self.assertEqual(self.approved('send', pid, nonce, now=later)['result'], 'expired (over 24 h old)')
        self.assertEqual(self.box.drafts_sent, [])

    def test_changed_draft_refused(self):
        pid, nonce = self.ask()
        self.box.items['D1']['Body'] = {'BodyType': 'Text', 'Value': 'Edited after the preview.'}
        self.assertEqual(self.approved('send', pid, nonce), {'ok': False, 'result': 'changed since preview'})
        self.assertEqual(self.box.drafts_sent, [])

    def test_discard_and_malformed(self):
        pid, nonce = self.ask()
        self.assertTrue(self.approved('discard', pid, nonce)['ok'])
        self.assertEqual(self.box.drafts_sent, [])
        self.assertIn('D1', self.box.items)
        for args in (('send', 'zz', nonce), ('forward', pid, nonce), ('send', pid, 'short')):
            self.assertEqual(self.approved(*args)['result'], 'malformed request')

    def test_hidden_entry_prints_ok_result_without_nonce(self):
        buf = io.StringIO()
        with mock.patch.object(approve, 'approved', return_value={'ok': False, 'result': 'wrong nonce'}), \
                redirect_stdout(buf):
            code = cli.main(['_approved', 'send', 'abcd1234', 'f' * 32])
        self.assertEqual(code, 2)
        self.assertEqual(json.loads(buf.getvalue()), {'ok': False, 'result': 'wrong nonce'})
        self.assertNotIn('f' * 32, buf.getvalue())


class SoftDeleteTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.log = Path(self.tmp.name) / 'state' / 'deleted.jsonl'
        self.box = FakeMailbox({'M1': {'folder': 'F-club', 'Subject': 'x'}, 'M2': {'folder': 'F-inbox'}})

    def tearDown(self):
        self.tmp.cleanup()

    def test_delete_is_a_move_to_deleted_items_only(self):
        out = mail.delete(self.box, ['M1', 'M2'], log_path=self.log)
        self.assertEqual(out['deleted'], 2)
        self.assertEqual({a for a, _ in self.box.sent}, {'FindFolder', 'GetItem', 'MoveItem'})
        moves = [p for a, p in self.box.sent if a == 'MoveItem']
        self.assertEqual([m['Body']['ToFolderId']['BaseFolderId']['Id'] for m in moves], ['F-trash'])
        recs = [json.loads(x) for x in self.log.read_text().splitlines()]
        self.assertEqual({(r['message_id'], r['original_folder_id']) for r in recs},
                         {('M1', 'F-club'), ('M2', 'F-inbox')})
        self.assertEqual({r['batch_id'] for r in recs}, {out['batch_id']})
        self.assertEqual(set(recs[0]), {'batch_id', 'ts', 'message_id', 'original_folder_id'})
        self.assertEqual(stat.S_IMODE(os.stat(self.log).st_mode), 0o600)
        for kind in ('HardDelete', 'SoftDelete', 'MoveToDeletedItems'):
            with self.assertRaises(owa.Refused):
                owa.Session(None, {}).call('DeleteItem', {'Body': {'DeleteType': kind, 'ItemIds': []}})
        for action in ('EmptyFolder', 'DeleteFolder'):
            with self.assertRaises(owa.Refused):
                owa.check_request(action, {'Body': {}})

    def test_restore_targets_original_folder(self):
        batch = mail.delete(self.box, ['M1', 'M2'], log_path=self.log)['batch_id']
        self.box.sent.clear()
        out = mail.restore(self.box, [batch], log_path=self.log)
        self.assertEqual(out['restored'], 2)
        targets = sorted(p['Body']['ToFolderId']['BaseFolderId']['Id'] for a, p in self.box.sent if a == 'MoveItem')
        self.assertEqual(targets, ['F-club', 'F-inbox'])
        self.assertEqual((self.box.items['M1']['folder'], self.box.items['M2']['folder']), ('F-club', 'F-inbox'))
        # by message id too; a message no longer in Deleted Items is left alone
        out = mail.restore(self.box, ['M1'], log_path=self.log)
        self.assertEqual(out['restored'], 0)
        self.assertIn('not in Deleted Items', out['errors'][0]['error'])


if __name__ == '__main__':
    unittest.main()
