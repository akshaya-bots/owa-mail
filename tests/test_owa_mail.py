"""Unit tests: safety allowlist, UpdateItem validation, forwarding-rule protection, signed-out mapping, parsing.
Fixtures are hand-written fake data; no real mail and no auth values."""
import unittest

from owa_mail import cli, mail, owa


class FakePage:
    url = 'https://outlook.cloud.microsoft/mail/'

    def __init__(self):
        self.calls = 0

    def evaluate(self, *a, **k):
        self.calls += 1
        raise AssertionError('no request may be sent')


class SafetyTests(unittest.TestCase):
    def test_allowlist_refuses_forbidden_actions_before_any_request(self):
        page = FakePage()
        s = owa.Session(page, {})
        for action in ('CreateItem', 'DeleteItem', 'SendItem'):
            with self.assertRaises(owa.Refused):
                s.call(action, {'__type': f'{action}JsonRequest:#Exchange', 'Body': {}})
        self.assertEqual(page.calls, 0)

    def test_update_item_only_read_and_flag(self):
        def payload(field, item, **body):
            return {'__type': 'UpdateItemJsonRequest:#Exchange', 'Header': owa.header(), 'Body': {
                '__type': 'UpdateItemRequest:#Exchange', 'ConflictResolution': 'AlwaysOverwrite',
                'MessageDisposition': 'SaveOnly', 'SuppressReadReceipts': True, **body,
                'ItemChanges': [{'__type': 'ItemChange:#Exchange', 'ItemId': {'__type': 'ItemId:#Exchange', 'Id': 'x'},
                                 'Updates': [{'__type': 'SetItemField:#Exchange',
                                              'Path': {'__type': 'PropertyUri:#Exchange', 'FieldURI': field},
                                              'Item': {'__type': 'Message:#Exchange', **item}}]}]}}
        owa.check_request('UpdateItem', payload('IsRead', {'IsRead': True}))
        owa.check_request('UpdateItem', payload('Flag', {'Flag': {'FlagStatus': 'NotFlagged'}}))
        bad = [payload('Subject', {'Subject': 'hi'}),
               payload('IsRead', {'IsRead': True, 'Subject': 'hi'}),
               payload('ToRecipients', {'ToRecipients': []}),
               payload('IsRead', {'IsRead': True}, MessageDisposition='SendAndSaveCopy'),
               payload('IsRead', {'IsRead': True}, SuppressReadReceipts=False)]
        for p in bad:
            with self.assertRaises(owa.Refused):
                owa.check_request('UpdateItem', p)

    def test_rules_delete_refuses_forwarding_rule(self):
        rules = [{'Name': 'Forward to Gmail', 'Identity': {'RawIdentity': '1'},
                  'ForwardTo': [{'RawIdentity': 'someone@example.com'}], 'RedirectTo': None},
                 {'Name': 'Canvas', 'Identity': {'RawIdentity': '2'}, 'ForwardTo': None}]

        class FakeSession:
            sent = []

            def call(self, action, payload):
                self.sent.append(action)
                return {'WasSuccessful': True, 'InboxRuleCollection': {'InboxRules': rules}}

        s = FakeSession()
        with self.assertRaises(owa.Refused):
            mail.rules_delete(s, 'forward to gmail')
        with self.assertRaises(owa.Refused):
            mail.rules_delete(s, '1')
        self.assertNotIn('RemoveInboxRule', s.sent)
        self.assertEqual(mail.pick_rule_to_delete(rules, 'Canvas')['Name'], 'Canvas')

    def test_signed_out_maps_to_exit_3(self):
        for status in (401, 440):
            with self.assertRaises(owa.SignedOut):
                owa.check_http(status, '')
        self.assertTrue(owa.is_login_url('https://login.microsoftonline.com/common/oauth2/authorize?x=1'))
        self.assertFalse(owa.is_login_url('https://outlook.cloud.microsoft/mail/'))
        self.assertEqual(cli.exit_code_for(owa.SignedOut()), (3, {'error': 'signed_out'}))
        self.assertEqual(cli.exit_code_for(owa.Refused('no'))[0], 2)

    def test_parse_find_item_response(self):
        data = {'Body': {'__type': 'FindItemResponse:#Exchange', 'ResponseMessages': {'Items': [{
            '__type': 'FindItemResponseMessage:#Exchange', 'ResponseCode': 'NoError', 'ResponseClass': 'Success',
            'RootFolder': {'Items': [
                {'__type': 'Message:#Exchange', 'ItemId': {'Id': 'AAk-fake-1', 'ChangeKey': 'ck'},
                 'Subject': 'Sample digest', 'DateTimeReceived': '2026-01-02T03:04:05-05:00',
                 'From': {'Mailbox': {'Name': 'Sample Sender', 'EmailAddress': 'sender@example.com'}},
                 'IsRead': False, 'Flag': {'FlagStatus': 'Flagged'}, 'HasAttachments': True,
                 'Preview': 'sample preview'},
                {'__type': 'Message:#Exchange', 'ItemId': {'Id': 'AAk-fake-2'}, 'Subject': 'Second',
                 'Sender': {'Mailbox': {'EmailAddress': 'only@example.com'}}, 'IsRead': True,
                 'Flag': {'FlagStatus': 'NotFlagged'}}]}}]}}}
        self.assertEqual(owa.parse_find_item(data), [
            {'id': 'AAk-fake-1', 'from': 'Sample Sender <sender@example.com>', 'subject': 'Sample digest',
             'received': '2026-01-02T03:04:05-05:00', 'is_read': False, 'flagged': True,
             'has_attachments': True, 'preview': 'sample preview'},
            {'id': 'AAk-fake-2', 'from': 'only@example.com', 'subject': 'Second', 'received': None,
             'is_read': True, 'flagged': False, 'has_attachments': False, 'preview': ''}])


if __name__ == '__main__':
    unittest.main()
