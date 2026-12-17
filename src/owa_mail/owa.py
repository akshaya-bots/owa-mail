"""Outlook web's own Exchange JSON calls (/owa/service.svc?action=...), sent from inside the signed-in page.

Auth headers are copied in memory from one of the page's own service.svc requests and handed straight back
to the page's fetch(); they are never printed, logged or written anywhere."""
import contextlib
import json
import sys
import time
from urllib.parse import urlsplit

from . import browser, config

LOGIN_HOSTS = ('login.microsoftonline.com', 'login.live.com', 'login.windows.net')
# Header names copied from the page's own requests (values stay in memory only).
AUTH_HEADER_NAMES = ('authorization', 'x-anchormailbox', 'x-tenantid', 'x-owa-hosted-ux', 'x-req-source',
                     'x-client-version', 'x-owa-sessionid', 'prefer')
HARVEST_EXISTING_S = 10
HARVEST_NEW_S = 90
LOGIN_WAIT_S = 600

# The only Exchange actions this tool may ever send. Everything else is refused before any request.
ALLOWED_ACTIONS = frozenset({
    'FindFolder', 'GetFolder', 'FindItem', 'GetItem', 'MoveItem', 'UpdateItem', 'CreateFolder',
    'GetInboxRule', 'NewInboxRule', 'RemoveInboxRule', 'CreateItem', 'CreateAttachmentFromLocalFile',
})
# Sending an existing draft: allowed ONLY through Session.send_approved_draft (the `_approved send` path after
# the human's Telegram tap). check_request never accepts it: a SendAndSaveCopy UpdateItem fails validate_update_item.
SEND_DRAFT_ACTIONS = frozenset({'UpdateItem'})
FORWARDING_RULE_KEYS = ('ForwardTo', 'ForwardAsAttachmentTo', 'RedirectTo', 'SendTextMessageNotificationTo')


class Refused(Exception):
    """A request this tool must not make (exit 2)."""


class SignedOut(Exception):
    """Outlook is not signed in (exit 3)."""


class OwaError(Exception):
    """Exchange returned an error (exit 1)."""


def header():
    return {'__type': 'JsonRequestHeaders:#Exchange', 'RequestServerVersion': 'V2018_01_08',
            'TimeZoneContext': {'__type': 'TimeZoneContext:#Exchange',
                                'TimeZoneDefinition': {'__type': 'TimeZoneDefinitionType:#Exchange',
                                                       'Id': config.timezone()}}}


# ---------------------------------------------------------------- payload validation (enforced on every call)

def _only(d, allowed, where):
    if not isinstance(d, dict):
        raise Refused(f'{where}: expected an object')
    extra = set(d) - set(allowed)
    if extra:
        raise Refused(f'{where}: field(s) not allowed: {", ".join(sorted(extra))}')


def validate_update_item(payload, created_ids=()):
    """UpdateItem may set only IsRead and Flag(FlagStatus), save-only, read receipts suppressed. It may also set an
    HTML Body, but only on a draft CreateItem returned in this same run (created_ids): the inline-image cid fix."""
    _only(payload, {'__type', 'Header', 'Body'}, 'UpdateItem')
    body = payload.get('Body')
    _only(body, {'__type', 'ItemChanges', 'ConflictResolution', 'MessageDisposition', 'SuppressReadReceipts'},
          'UpdateItem.Body')
    if body.get('MessageDisposition') != 'SaveOnly':
        raise Refused('UpdateItem: MessageDisposition must be SaveOnly')
    if body.get('SuppressReadReceipts') is not True:
        raise Refused('UpdateItem: SuppressReadReceipts must be true')
    changes = body.get('ItemChanges')
    if not isinstance(changes, list) or not changes:
        raise Refused('UpdateItem: ItemChanges must be a non-empty list')
    for change in changes:
        _only(change, {'__type', 'ItemId', 'Updates'}, 'UpdateItem.ItemChange')
        _only(change.get('ItemId'), {'__type', 'Id', 'ChangeKey'}, 'UpdateItem.ItemId')
        updates = change.get('Updates')
        if not isinstance(updates, list) or not updates:
            raise Refused('UpdateItem: Updates must be a non-empty list')
        for upd in updates:
            _only(upd, {'__type', 'Path', 'Item'}, 'UpdateItem.Update')
            if upd.get('__type') != 'SetItemField:#Exchange':
                raise Refused('UpdateItem: only SetItemField is allowed')
            path = upd.get('Path')
            _only(path, {'__type', 'FieldURI'}, 'UpdateItem.Path')
            field = path.get('FieldURI')
            item = upd.get('Item')
            if field == 'IsRead':
                _only(item, {'__type', 'IsRead'}, 'UpdateItem.Item')
                if not isinstance(item.get('IsRead'), bool):
                    raise Refused('UpdateItem: IsRead must be true or false')
            elif field == 'Flag':
                _only(item, {'__type', 'Flag'}, 'UpdateItem.Item')
                _only(item.get('Flag'), {'__type', 'FlagStatus'}, 'UpdateItem.Flag')
                if item['Flag'].get('FlagStatus') not in ('Flagged', 'NotFlagged'):
                    raise Refused('UpdateItem: FlagStatus must be Flagged or NotFlagged')
            elif field == 'Body':
                if not change['ItemId'].get('Id') or change['ItemId']['Id'] not in created_ids:
                    raise Refused('UpdateItem: Body may change only on the draft this command just created')
                _only(item, {'__type', 'Body'}, 'UpdateItem.Item')
                _only(item.get('Body'), _BODY_KEYS, 'UpdateItem.Body.Body')
                if item['Body'].get('BodyType') != 'HTML' or not isinstance(item['Body'].get('Value'), str):
                    raise Refused('UpdateItem: Body must be an HTML body')
            else:
                raise Refused(f'UpdateItem: field {field!r} may not be changed')


def validate_new_inbox_rule(payload):
    """NewInboxRule may build only move-to-folder rules (optionally mark-read)."""
    _only(payload, {'__type', 'Header', 'InboxRule'}, 'NewInboxRule')
    rule = payload.get('InboxRule')
    _only(rule, {'Name', 'FromAddressContainsWords', 'SubjectContainsWords', 'MoveToFolder', 'MarkAsRead',
                 'StopProcessingRules'}, 'NewInboxRule.InboxRule')
    _only(rule.get('MoveToFolder'), {'RawIdentity'}, 'NewInboxRule.MoveToFolder')
    if not rule['MoveToFolder'].get('RawIdentity'):
        raise Refused('NewInboxRule: a MoveToFolder action is required')
    if not (rule.get('FromAddressContainsWords') or rule.get('SubjectContainsWords')):
        raise Refused('NewInboxRule: a from-address or subject condition is required')


_BODY_KEYS = {'__type', 'BodyType', 'Value'}
_RECIPIENT_KEYS = {'__type', 'EmailAddress', 'Name'}
CREATE_ITEM_TYPES = {
    'Message:#Exchange': {'__type', 'Subject', 'Body', 'ToRecipients', 'CcRecipients', 'BccRecipients'},
    'ReplyToItem:#Exchange': {'__type', 'ReferenceItemId', 'NewBodyContent'},
    'ReplyAllToItem:#Exchange': {'__type', 'ReferenceItemId', 'NewBodyContent'},
}


def _drafts_target(ref):
    return (isinstance(ref, dict) and set(ref) <= {'__type', 'BaseFolderId'}
            and isinstance(ref.get('BaseFolderId'), dict)
            and ref['BaseFolderId'].get('__type') == 'DistinguishedFolderId:#Exchange'
            and ref['BaseFolderId'].get('Id') == 'drafts' and set(ref['BaseFolderId']) <= {'__type', 'Id'})


def validate_create_item(payload):
    """CreateItem may only SAVE one draft (new message, reply or reply-all) into Drafts. Never sends."""
    _only(payload, {'__type', 'Header', 'Body'}, 'CreateItem')
    body = payload.get('Body')
    _only(body, {'__type', 'Items', 'MessageDisposition', 'SavedItemFolderId', 'ComposeOperation',
                 'SuppressMarkAsReadOnReplyOrForward'}, 'CreateItem.Body')
    if body.get('MessageDisposition') != 'SaveOnly':
        raise Refused('CreateItem: MessageDisposition must be SaveOnly')
    if not _drafts_target(body.get('SavedItemFolderId')):
        raise Refused('CreateItem: SavedItemFolderId must be Drafts')
    items = body.get('Items')
    if not isinstance(items, list) or len(items) != 1:
        raise Refused('CreateItem: exactly one item')
    item = items[0]
    kind = item.get('__type') if isinstance(item, dict) else None
    if kind not in CREATE_ITEM_TYPES:
        raise Refused(f'CreateItem: item type {kind!r} is not allowed')
    _only(item, CREATE_ITEM_TYPES[kind], 'CreateItem.Item')
    for key in ('Body', 'NewBodyContent'):
        if key in item:
            _only(item[key], _BODY_KEYS, f'CreateItem.{key}')
    for key in ('ToRecipients', 'CcRecipients', 'BccRecipients'):
        for r in item.get(key) or []:
            _only(r, _RECIPIENT_KEYS, f'CreateItem.{key}')
    if kind != 'Message:#Exchange':
        _only(item.get('ReferenceItemId'), {'__type', 'Id', 'ChangeKey'}, 'CreateItem.ReferenceItemId')


def validate_send_draft(payload):
    """The one send shape (Outlook web's own: UpdateItem + SendAndSaveCopy on a saved draft). It changes nothing
    in the draft (a no-op IsRead=true) and pins the ChangeKey read at approval time with NeverOverwrite, so a draft
    edited after the hash check is refused by Exchange instead of sent."""
    _only(payload, {'__type', 'Header', 'Body'}, 'SendDraft')
    body = payload.get('Body')
    _only(body, {'__type', 'ItemChanges', 'ConflictResolution', 'MessageDisposition', 'SuppressReadReceipts',
                 'ComposeOperation'}, 'SendDraft.Body')
    if body.get('MessageDisposition') != 'SendAndSaveCopy':
        raise Refused('SendDraft: MessageDisposition must be SendAndSaveCopy')
    if body.get('ConflictResolution') != 'NeverOverwrite':
        raise Refused('SendDraft: ConflictResolution must be NeverOverwrite')
    changes = body.get('ItemChanges')
    if not isinstance(changes, list) or len(changes) != 1:
        raise Refused('SendDraft: exactly one draft')
    change = changes[0]
    _only(change, {'__type', 'ItemId', 'Updates'}, 'SendDraft.ItemChange')
    _only(change.get('ItemId'), {'__type', 'Id', 'ChangeKey'}, 'SendDraft.ItemId')
    if not (change['ItemId'].get('Id') and change['ItemId'].get('ChangeKey')):
        raise Refused('SendDraft: ItemId needs Id and ChangeKey')
    upd = change.get('Updates')
    if not (isinstance(upd, list) and len(upd) == 1 and isinstance(upd[0], dict)
            and upd[0].get('__type') == 'SetItemField:#Exchange'
            and (upd[0].get('Path') or {}).get('FieldURI') == 'IsRead'
            and upd[0].get('Item') == {'__type': 'Message:#Exchange', 'IsRead': True}):
        raise Refused('SendDraft: the only update allowed is the no-op IsRead=true')


_ATTACHMENT_KEYS = {'__type', 'Name', 'ContentType', 'Content', 'IsInline', 'ContentId'}


def validate_create_attachment(payload, parent_id, created_ids):
    """CreateAttachmentFromLocalFile (Outlook web's own action) may add only plain file attachments (base64
    Content) to the draft this same command just created with CreateItem: parent_id is passed explicitly and must
    be an id CreateItem returned in this run. No item, reference or link attachments; nothing here sends."""
    _only(payload, {'__type', 'Header', 'Body'}, 'CreateAttachment')
    body = payload.get('Body')
    _only(body, {'__type', 'ParentItemId', 'Attachments', 'RequireImageType', 'IncludeContentIdInResponse',
                 'ClientSupportsIrm'}, 'CreateAttachment.Body')
    if not parent_id or parent_id not in created_ids:
        raise Refused('CreateAttachment: parent must be the draft this command just created')
    ref = body.get('ParentItemId')
    _only(ref, {'__type', 'Id', 'ChangeKey'}, 'CreateAttachment.ParentItemId')
    if ref.get('Id') != parent_id:
        raise Refused('CreateAttachment: ParentItemId is not the draft this command just created')
    for key in ('RequireImageType', 'IncludeContentIdInResponse', 'ClientSupportsIrm'):
        if key in body and not isinstance(body[key], bool):
            raise Refused(f'CreateAttachment: {key} must be true or false')
    atts = body.get('Attachments')
    if not isinstance(atts, list) or not atts:
        raise Refused('CreateAttachment: Attachments must be a non-empty list')
    for a in atts:
        _only(a, _ATTACHMENT_KEYS, 'CreateAttachment.Attachment')
        if a.get('__type') != 'FileAttachment:#Exchange':
            raise Refused('CreateAttachment: only FileAttachment is allowed')
        if not (isinstance(a.get('Name'), str) and a['Name'] and isinstance(a.get('Content'), str) and a['Content']):
            raise Refused('CreateAttachment: a file attachment needs Name and Content')
        if not isinstance(a.get('IsInline', False), bool):
            raise Refused('CreateAttachment: IsInline must be true or false')
        if a.get('IsInline') and not (isinstance(a.get('ContentId'), str) and a['ContentId']):
            raise Refused('CreateAttachment: an inline attachment needs a ContentId')


VALIDATORS = {'UpdateItem': validate_update_item, 'NewInboxRule': validate_new_inbox_rule,
              'CreateItem': validate_create_item, 'CreateAttachmentFromLocalFile': validate_create_attachment}


def check_request(action, payload, parent_id=None, created_ids=()):
    """Raise Refused unless this exact request is allowed. Runs before anything is sent. created_ids = the ids
    CreateItem returned in this run (attachment parents, UpdateItem Body targets); parent_id = the attachment's
    target draft, passed explicitly."""
    if action not in ALLOWED_ACTIONS:
        raise Refused(f'action {action!r} is not on the allowlist')
    validator = VALIDATORS.get(action)
    if action == 'CreateAttachmentFromLocalFile':
        validator(payload, parent_id, created_ids)
    elif action == 'UpdateItem':
        validator(payload, created_ids)
    elif validator:
        validator(payload)


def is_forwarding_rule(rule):
    return any(rule.get(k) for k in FORWARDING_RULE_KEYS)


def is_login_url(url):
    try:
        return urlsplit(url).netloc.lower() in LOGIN_HOSTS
    except Exception:
        return False


def check_http(status, text):
    """Map the HTTP outcome of a service.svc call to SignedOut / OwaError / parsed JSON."""
    if status in (401, 440):
        raise SignedOut()
    if status != 200:
        raise OwaError(f'HTTP {status}')
    try:
        return json.loads(text)
    except ValueError:
        raise OwaError('response was not JSON') from None


def response_items(data):
    """The ResponseMessages items of an EWS-style response; raises OwaError for an Error item."""
    items = (((data or {}).get('Body') or {}).get('ResponseMessages') or {}).get('Items') or []
    for it in items:
        if it.get('ResponseClass') == 'Error':
            code = it.get('ResponseCode', 'Error')
            if code in ('ErrorAccessDenied', 'ErrorInvalidSecurityToken'):
                raise SignedOut() if code == 'ErrorInvalidSecurityToken' else OwaError(code)
            raise OwaError(f'{code}: {it.get("MessageText", "")}'.strip(': '))
    return items


# ---------------------------------------------------------------- parsing

def _mailbox(m):
    mb = (m or {}).get('Mailbox') or {}
    name, addr = mb.get('Name') or '', mb.get('EmailAddress') or ''
    return f'{name} <{addr}>' if name and addr and name != addr else (addr or name)


def message_summary(item):
    return {
        'id': (item.get('ItemId') or {}).get('Id'),
        'from': _mailbox(item.get('From') or item.get('Sender')),
        'subject': item.get('Subject', ''),
        'received': item.get('DateTimeReceived'),
        'is_read': bool(item.get('IsRead')),
        'flagged': ((item.get('Flag') or {}).get('FlagStatus') == 'Flagged'),
        'has_attachments': bool(item.get('HasAttachments')),
        'preview': item.get('Preview', ''),
    }


def parse_find_item(data):
    out = []
    for it in response_items(data):
        out.extend(message_summary(m) for m in ((it.get('RootFolder') or {}).get('Items') or []))
    return out


# ---------------------------------------------------------------- session

class Session:
    def __init__(self, page, auth):
        self._page = page
        self._auth = auth     # in memory only; never printed or stored
        self._created = set()  # item ids CreateItem returned in this run (the only valid attachment parents)

    def call(self, action, payload, parent_id=None):
        check_request(action, payload, parent_id, self._created)
        data = self._post(action, payload)
        if action == 'CreateItem':
            for it in (((data or {}).get('Body') or {}).get('ResponseMessages') or {}).get('Items') or []:
                if it.get('ResponseClass') == 'Success':
                    self._created.update((m.get('ItemId') or {}).get('Id') for m in it.get('Items') or [])
        return data

    def send_approved_draft(self, action, payload):
        """Send one saved draft. Called only by approve.approved('send', ...) after the nonce, age and content-hash
        checks; its own allowlist and validator, independent of check_request (which refuses this shape)."""
        if action not in SEND_DRAFT_ACTIONS:
            raise Refused(f'action {action!r} is not on the send allowlist')
        validate_send_draft(payload)
        return self._post(action, payload)

    def _post(self, action, payload):
        if is_login_url(self._page.url):
            raise SignedOut()
        res = self._page.evaluate(
            '''async ({url, action, auth, body}) => {
                const headers = Object.assign({}, auth, {'action': action, 'x-owa-actionsource': action,
                    'content-type': 'application/json; charset=utf-8'});
                const r = await fetch(url, {method: 'POST', credentials: 'include', headers,
                                            body: JSON.stringify(body)});
                return {status: r.status, text: await r.text()};
            }''',
            {'url': config.service_url(action), 'action': action, 'auth': self._auth, 'body': payload})
        return check_http(res['status'], res['text'])


def _is_auth_svc(req):
    try:
        u = urlsplit(req.url)
        return (u.netloc == config.outlook_host() and u.path.endswith('/service.svc')
                and 'authorization' in req.headers)
    except Exception:
        return False


def _wait_for(page, holder, seconds):
    deadline = time.monotonic() + seconds
    while not holder and time.monotonic() < deadline:
        if is_login_url(page.url):
            raise SignedOut()
        page.wait_for_timeout(250)      # lets Playwright deliver request events
    return bool(holder)


@contextlib.contextmanager
def session():
    """A Session on an Outlook tab: reuse an open one if it shows auth traffic, else open (and later close) one."""
    with browser.outlook_context() as ctx:
        holder = {}

        def on_request(req):
            if not holder and _is_auth_svc(req):
                h = req.headers
                holder.update({k: h[k] for k in AUTH_HEADER_NAMES if k in h})

        ctx.on('request', on_request)
        opened = None
        try:
            page = next((p for p in ctx.pages if browser.is_outlook(p)), None)
            if page is not None and is_login_url(page.url):
                raise SignedOut()
            if page is None or not _wait_for(page, holder, HARVEST_EXISTING_S):
                opened = page = ctx.new_page()
                browser.blocks_signout(page)
                page.goto(config.mail_url(), wait_until='domcontentloaded', timeout=60000)
                if not _wait_for(page, holder, HARVEST_NEW_S):
                    if is_login_url(page.url):
                        raise SignedOut()
                    raise OwaError('Outlook web made no authenticated request; is it signed in?')
            yield Session(page, dict(holder))
        finally:
            holder.clear()
            with contextlib.suppress(Exception):
                ctx.remove_listener('request', on_request)
            if opened is not None:
                with contextlib.suppress(Exception):
                    opened.close()


class LoginTimeout(SignedOut):
    """`login` saw no signed-in Outlook page in time (exit 3)."""


def _on_mail_path(page):
    with contextlib.suppress(Exception):
        u = urlsplit(page.url)
        return u.hostname == config.outlook_host() and u.path.startswith('/mail')
    return False


def login(wait_s=LOGIN_WAIT_S):
    """`owa-mail login`: open the profile in a visible window at OWA_MAIL_URL and let the person sign in (this never
    types credentials). Done once the page is on the mail host's /mail/ path and has made an authenticated
    service.svc request (only the fact is noted; no header value is kept). Raises LoginTimeout after wait_s."""
    url = config.mail_url()
    with browser.headed_context() as ctx:
        seen = []

        def on_request(req):
            if not seen and _is_auth_svc(req):
                seen.append(True)

        ctx.on('request', on_request)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        browser.blocks_signout(page)
        print(f'A browser window is open at {url}. Sign in there (including MFA) and answer Yes to '
              f'"Stay signed in?". Waiting up to {wait_s // 60} minutes.', file=sys.stderr, flush=True)
        page.goto(url, wait_until='domcontentloaded', timeout=60000)
        deadline = time.monotonic() + wait_s
        while time.monotonic() < deadline:
            if seen and _on_mail_path(page):
                return
            page.wait_for_timeout(500)      # lets Playwright deliver request events
        raise LoginTimeout()
