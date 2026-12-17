"""Mailbox operations built on owa.Session.call. Every request goes through owa.check_request."""
import base64
import datetime
import html
import json
import mimetypes
import os
import re
import secrets
from html.parser import HTMLParser
from pathlib import Path

from . import config
from .owa import (OwaError, Refused, SignedOut, _mailbox, header, is_forwarding_rule, message_summary,
                  response_items)

LIST_PROPS = ('From', 'Sender', 'Subject', 'DateTimeReceived', 'IsRead', 'Flag', 'HasAttachments', 'Preview',
              'DisplayTo', 'DisplayCc')
READ_PROPS = ('From', 'Sender', 'ToRecipients', 'CcRecipients', 'Subject', 'DateTimeReceived', 'DateTimeSent',
              'IsRead', 'Flag', 'HasAttachments', 'ParentFolderId', 'Body', 'Attachments')
RECIPIENT_PROPS = ('ToRecipients', 'CcRecipients', 'BccRecipients')
FOLDER_PROPS = ('FolderDisplayName','TotalCount', 'UnreadCount', 'ParentFolderId', 'DistinguishedFolderId',
                'FolderClass')
# This server never returns ParentFolderId; a folder's PR_SOURCE_KEY equals its items' PR_PARENT_SOURCE_KEY.
SOURCE_KEY = {'__type': 'ExtendedPropertyUri:#Exchange', 'PropertyTag': '0x65E0', 'PropertyType': 'Binary'}
PARENT_SOURCE_KEY = {'__type': 'ExtendedPropertyUri:#Exchange', 'PropertyTag': '0x65E1', 'PropertyType': 'Binary'}
# Contains on From misses full external addresses and all display names, so --from also tries
# PR_SENDER_SMTP_ADDRESS, PR_SENT_REPRESENTING_SMTP_ADDRESS, PR_SENDER_NAME, PR_SENT_REPRESENTING_NAME.
SENDER_TAGS = ('0x5D01', '0x5D02', '0x0C1A', '0x0042')
NOT_IN_ALL_FOLDERS = ('deleteditems', 'junkemail')   # only when named with --folder
PAGE = 500              # FindItem page size per folder
SCAN_CAP = 20000        # most items one client-side recipient scan looks at
GETITEM_BATCH = 100
MAX_ATTACHMENT_BYTES = 25 * 1024 * 1024
INLINE_IMAGE_TYPES = {'.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png'}


class UsageError(Exception):
    """Bad arguments (exit 2)."""


def _deleted_log():
    return config.state_dir() / 'deleted.jsonl'


def _props(names):
    return [{'__type': 'PropertyUri:#Exchange', 'FieldURI': n} for n in names]


def _item_ids(ids):
    return [{'__type': 'ItemId:#Exchange', 'Id': i} for i in ids]


def _req(kind, body):
    return {'__type': f'{kind}JsonRequest:#Exchange', 'Header': header(),
            'Body': {'__type': f'{kind}Request:#Exchange', **body}}


# ---------------------------------------------------------------- folders

def _all_folders(s):
    data = s.call('FindFolder', _req('FindFolder', {
        'FolderShape': {'__type': 'FolderResponseShape:#Exchange', 'BaseShape': 'IdOnly',
                        'AdditionalProperties': _props(FOLDER_PROPS) + [SOURCE_KEY]},
        'Paging': {'__type': 'IndexedPageView:#Exchange', 'BasePoint': 'Beginning', 'Offset': 0,
                   'MaxEntriesReturned': 1000},
        'ParentFolderIds': [{'__type': 'DistinguishedFolderId:#Exchange', 'Id': 'msgfolderroot'}],
        'ReturnParentFolder': True, 'Traversal': 'Deep'}))
    folders, root_id = [], None
    for it in response_items(data):
        root = it.get('RootFolder') or {}
        root_id = ((root.get('ParentFolder') or {}).get('FolderId') or {}).get('Id')
        folders.extend(root.get('Folders') or [])
    return folders, root_id


def list_folders(s):
    folders, root_id = _all_folders(s)
    names = {(f.get('FolderId') or {}).get('Id'): f.get('DisplayName') for f in folders}
    out = []
    for f in folders:
        if f.get('FolderClass') not in (None, 'IPF.Note'):
            continue            # calendars, contacts, tasks, notes ...
        pid = (f.get('ParentFolderId') or {}).get('Id')
        out.append({'name': f.get('DisplayName'), 'id': (f.get('FolderId') or {}).get('Id'),
                    'total': f.get('TotalCount'), 'unread': f.get('UnreadCount'),
                    'parent': None if pid == root_id else names.get(pid, pid)})
    return out


def _xval(obj, tag):
    for p in (obj or {}).get('ExtendedProperty') or []:
        if ((p.get('ExtendedFieldURI') or {}).get('PropertyTag') or '').lower() == tag.lower():
            return p.get('Value')
    return None


def mail_folders(folders):
    """Mail folders (IPF.Note) as {id, name, dist, skey} from _all_folders' list."""
    return [{'id': f['FolderId']['Id'], 'name': f.get('DisplayName'), 'dist': f.get('DistinguishedFolderId'),
             'skey': _xval(f, SOURCE_KEY['PropertyTag'])}
            for f in folders if f.get('FolderClass') in (None, 'IPF.Note') and f.get('FolderId')]


def resolve_folder(s, spec, folders=None):
    """Folder id for a name (case-insensitive), a well-known name such as inbox/archive, or an id."""
    if folders is None:
        folders, _ = _all_folders(s)
    want = spec.strip().casefold()
    matchers = (lambda f: (f.get('FolderId') or {}).get('Id') == spec,
                lambda f: (f.get('DistinguishedFolderId') or '').casefold() == want,
                lambda f: (f.get('DisplayName') or '').casefold() == want)
    for match in matchers:
        hits = [f for f in folders if match(f)]
        if len(hits) == 1:
            return hits[0]['FolderId']['Id']
        if len(hits) > 1:
            raise UsageError(f'folder name {spec!r} is ambiguous ({len(hits)} folders); use its id')
    raise UsageError(f'no folder named {spec!r}')


def _folder_ref(fid):
    return {'__type': 'TargetFolderId:#Exchange', 'BaseFolderId': {'__type': 'FolderId:#Exchange', 'Id': fid}}


def make_folder(s, name, parent):
    pid = resolve_folder(s, parent)
    data = s.call('CreateFolder', _req('CreateFolder', {
        'ParentFolderId': _folder_ref(pid),
        'Folders': [{'__type': 'Folder:#Exchange', 'DisplayName': name}]}))
    for it in response_items(data):
        for f in it.get('Folders') or []:
            return {'name': name, 'id': (f.get('FolderId') or {}).get('Id'), 'parent': parent}
    raise OwaError('CreateFolder returned no folder')


# ---------------------------------------------------------------- messages

def _uri(field):
    return {'__type': 'PropertyUri:#Exchange', 'FieldURI': field}


def _contains(path, text):
    return {'__type': 'Contains:#Exchange', 'ContainmentMode': 'Substring', 'ContainmentComparison': 'IgnoreCase',
            'Item': path, 'Constant': {'__type': 'Constant:#Exchange', 'Value': text}}


def _compare(kind, field, value):
    return {'__type': f'{kind}:#Exchange', 'Item': _uri(field),
            'FieldURIOrConstant': {'__type': 'FieldURIOrConstantType:#Exchange',
                                   'Item': {'__type': 'Constant:#Exchange', 'Value': value}}}


def _date(text, flag):
    try:
        return datetime.date.fromisoformat(text).isoformat() + 'T00:00:00'
    except (TypeError, ValueError):
        raise UsageError(f'{flag} must be YYYY-MM-DD') from None


def build_restriction(query=None, unread=False, from_text=None, since=None, before=None, conversation_id=None):
    """Server-side part of a message filter (And of the given parts), or None. --to is filtered client-side:
    Exchange refuses restrictions on recipient collections (ErrorUnsupportedPathForQuery)."""
    parts = []
    if unread:
        parts.append(_compare('IsEqualTo', 'IsRead', 'false'))
    if query:       # case-insensitive substring of subject or body (OWA ignores EWS QueryString here)
        parts.append({'__type': 'Or:#Exchange', 'Items': [_contains(_uri(f), query) for f in ('Subject', 'Body')]})
    if from_text:   # address (From) or display name (sender / sent-representing name)
        parts.append({'__type': 'Or:#Exchange', 'Items': [_contains(_uri('From'), from_text)] + [
            _contains({'__type': 'ExtendedPropertyUri:#Exchange', 'PropertyTag': t, 'PropertyType': 'String'},
                      from_text) for t in SENDER_TAGS]})
    if since:
        parts.append(_compare('IsGreaterThanOrEqualTo', 'DateTimeReceived', _date(since, '--since')))
    if before:
        parts.append(_compare('IsLessThan', 'DateTimeReceived', _date(before, '--before')))
    if conversation_id:
        parts.append(_compare('IsEqualTo', 'ConversationId', conversation_id))
    if not parts:
        return None
    return {'__type': 'RestrictionType:#Exchange',
            'Item': parts[0] if len(parts) == 1 else {'__type': 'And:#Exchange', 'Items': parts}}


def pick_folders(folders, folder=None, all_folders=False):
    """Folders to search: the named one (default inbox), or with all_folders every mail folder except Deleted Items
    and Junk, plus a --folder named alongside (the only way to include those two)."""
    mf = mail_folders(folders)
    picked = []
    if all_folders:
        picked = [f for f in mf if f['dist'] not in NOT_IN_ALL_FOLDERS]
    if folder or not all_folders:
        fid = resolve_folder(None, folder or 'inbox', folders)
        picked += [f for f in mf if f['id'] == fid and f not in picked]
        if not any(f['id'] == fid for f in mf):
            raise UsageError(f'{folder!r} is not a mail folder')
    return picked


def _scan(s, folders, restriction, props, per_folder=None):
    """[(folder, item)] from several folders in one FindItem per page (Exchange answers per folder, in order),
    newest first within each folder. per_folder=None reads every item (capped at SCAN_CAP in total)."""
    out, offset, todo = [], 0, list(folders)
    while todo:
        n = PAGE if per_folder is None else min(PAGE, per_folder - offset)
        if n <= 0 or (per_folder is None and len(out) >= SCAN_CAP):
            break
        body = {'ParentFolderIds': [{'__type': 'FolderId:#Exchange', 'Id': f['id']} for f in todo],
                'ItemShape': {'__type': 'ItemResponseShape:#Exchange', 'BaseShape': 'IdOnly',
                              'AdditionalProperties': _props(props)},
                'Paging': {'__type': 'IndexedPageView:#Exchange', 'BasePoint': 'Beginning', 'Offset': offset,
                           'MaxEntriesReturned': n},
                'SortOrder': [{'__type': 'SortResults:#Exchange', 'Order': 'Descending',
                               'Path': _uri('DateTimeReceived')}],
                'Traversal': 'Shallow'}
        if restriction:
            body['Restriction'] = restriction
        answers = response_items(s.call('FindItem', _req('FindItem', body)))
        if len(answers) != len(todo):
            raise OwaError('FindItem answered a different number of folders than asked')
        still = []
        for f, ans in zip(todo, answers):
            root = ans.get('RootFolder') or {}
            items = root.get('Items') or []
            out.extend((f, it) for it in items)
            if len(items) >= n and not root.get('IncludesLastItemInRange', False):
                still.append(f)
        todo, offset = still, offset + n
    return out


def _per_item(data):
    """GetItem/MoveItem answers one by one: [(item dict | None, error code | None)]. SignedOut still raises."""
    out = []
    for it in ((((data or {}).get('Body') or {}).get('ResponseMessages') or {}).get('Items') or []):
        if it.get('ResponseClass') == 'Error':
            code = it.get('ResponseCode', 'Error')
            if code == 'ErrorInvalidSecurityToken':
                raise SignedOut()
            out.append((None, code))
        else:
            out.append(((it.get('Items') or [None])[0], None))
    return out


def get_items(s, ids, props, body_type=None, extra=()):
    """GetItem in batches. -> {id: item} for the ids Exchange returned, plus {id: error code}."""
    found, errors = {}, {}
    ids = list(dict.fromkeys(ids))
    for k in range(0, len(ids), GETITEM_BATCH):
        chunk = ids[k:k + GETITEM_BATCH]
        shape = {'__type': 'ItemResponseShape:#Exchange', 'BaseShape': 'IdOnly',
                 'AdditionalProperties': _props(props) + list(extra)}
        if body_type:
            shape['BodyType'] = body_type
        data = s.call('GetItem', _req('GetItem', {'ItemShape': shape, 'ItemIds': _item_ids(chunk)}))
        answers = _per_item(data)
        for i, (item, err) in zip(chunk, answers):
            if item is not None:
                found[i] = item
            else:
                errors[i] = err or 'not found'
    return found, errors


def _matches(text, *values):
    t = text.casefold()
    return any(t in (v or '').casefold() for v in values)


def _recipient_strings(item):
    return [_mailbox({'Mailbox': m}) for k in RECIPIENT_PROPS for m in (item.get(k) or [])]


def _summary(folder, item):
    out = message_summary(item)
    out['folder'] = folder['name']
    out['to'] = item.get('DisplayTo') or ''
    return out


def find_messages(s, folder=None, limit=25, offset=0, unread=False, query=None, from_text=None, to_text=None,
                  since=None, before=None, all_folders=False, either_text=None, oldest_first=False):
    """Messages matching the filters across the picked folders, newest first (oldest_first for history), after
    skipping `offset`. to_text / either_text (from OR to, for history) need a client-side recipient check."""
    if limit < 1:
        raise UsageError('--limit must be at least 1')
    if offset < 0:
        raise UsageError('--offset must be at least 0')
    folders, _ = _all_folders(s)
    picked = pick_folders(folders, folder, all_folders)
    restriction = build_restriction(query, unread, from_text, since, before)
    client_side = bool(to_text or either_text)
    rows = _scan(s, picked, restriction, LIST_PROPS, per_folder=None if (client_side or oldest_first)
                 else offset + limit)
    if client_side:
        want = to_text or either_text
        hits, unknown = [], []
        for f, it in rows:
            sender = _mailbox(it.get('From') or it.get('Sender'))
            if (either_text and _matches(want, sender)) or _matches(want, it.get('DisplayTo'), it.get('DisplayCc')):
                hits.append((f, it))
            else:
                unknown.append((f, it))
        found, _ = get_items(s, [it['ItemId']['Id'] for _, it in unknown], RECIPIENT_PROPS)
        hits += [(f, it) for f, it in unknown
                 if _matches(want, *_recipient_strings(found.get(it['ItemId']['Id']) or {}))]
        rows = hits
    rows.sort(key=lambda r: r[1].get('DateTimeReceived') or '', reverse=not oldest_first)
    return [_summary(f, it) for f, it in rows[offset:offset + limit]]


def history(s, address, since=None, limit=500):
    """Every message from OR to `address` in all mail folders (Sent Items and Archive included), oldest first."""
    return find_messages(s, limit=limit, since=since, all_folders=True, either_text=address, oldest_first=True)


def thread(s, item_id, bodies=False, max_chars=20000):
    """Every message in item_id's conversation across all mail folders (Sent Items included), oldest first."""
    found, errors = get_items(s, [item_id], ('ConversationId',))
    conv = ((found.get(item_id) or {}).get('ConversationId') or {}).get('Id')
    if not conv:
        raise OwaError(f'message not found ({errors.get(item_id, "no conversation id")})')
    folders, _ = _all_folders(s)
    rows = _scan(s, pick_folders(folders, None, all_folders=True), build_restriction(conversation_id=conv),
                 LIST_PROPS)
    rows.sort(key=lambda r: r[1].get('DateTimeReceived') or '')
    msgs = [_summary(f, it) for f, it in rows]
    if bodies and msgs:
        got, _ = get_items(s, [m['id'] for m in msgs], ('Body',), body_type='Text')
        for m in msgs:
            text = _body_text(got.get(m['id']) or {})
            m['body'], m['body_truncated'] = text[:max_chars], len(text) > max_chars
    return {'conversation_id': conv, 'messages': msgs}


class _Text(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts, self._skip = [], 0

    def handle_starttag(self, tag, attrs):
        if tag in ('script', 'style'):
            self._skip += 1
        elif tag in ('br', 'p', 'div', 'tr', 'li'):
            self.parts.append('\n')

    def handle_endtag(self, tag):
        if tag in ('script', 'style') and self._skip:
            self._skip -= 1

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)


def html_to_text(html):
    p = _Text()
    p.feed(html)
    return ''.join(p.parts)


def _recipients(lst):
    return [_mailbox({'Mailbox': m}) for m in (lst or [])]


def _body_text(m):
    body = m.get('Body') or {}
    text = body.get('Value') or ''
    if (body.get('BodyType') or '').upper() == 'HTML':
        text = html_to_text(text)
    return text


def _attachments(m):
    return [{'name': a.get('Name'), 'size': a.get('Size')} for a in (m.get('Attachments') or [])]


def read_messages(s, item_ids, max_chars):
    """Headers + plain-text body + attachment names/sizes for each id. GetItem does not change the read state.
    One id -> that message's object (as in v1); several -> {'messages': [...]} (unknown ids carry 'error')."""
    found, errors = get_items(s, item_ids, READ_PROPS, body_type='Text')
    out = []
    for i in item_ids:
        m = found.get(i)
        if m is None:
            out.append({'id': i, 'error': errors.get(i, 'not found')})
            continue
        doc = message_summary(m)
        doc.pop('preview', None)
        text = _body_text(m)
        doc.update({'to': _recipients(m.get('ToRecipients')), 'cc': _recipients(m.get('CcRecipients')),
                    'sent': m.get('DateTimeSent'), 'folder_id': (m.get('ParentFolderId') or {}).get('Id'),
                    'attachments': _attachments(m), 'body': text[:max_chars], 'body_truncated': len(text) > max_chars})
        out.append(doc)
    if len(item_ids) == 1:
        if 'error' in out[0]:
            raise OwaError(f'message not found ({out[0]["error"]})')
        return out[0]
    return {'messages': out}


def move(s, ids, folder):
    fid = resolve_folder(s, folder)
    data = s.call('MoveItem', _req('MoveItem', {
        'ToFolderId': _folder_ref(fid), 'ItemIds': _item_ids(ids), 'ReturnNewItemIds': True}))
    new_ids = [(i.get('ItemId') or {}).get('Id') for it in response_items(data) for i in (it.get('Items') or [])]
    return {'moved': len(ids), 'to_folder_id': fid, 'ids': new_ids}


# ---------------------------------------------------------------- soft delete / restore

def _move_each(s, ids, fid):
    """MoveItem ids to folder fid. -> [(id, error code | None)] in order."""
    data = s.call('MoveItem', _req('MoveItem', {
        'ToFolderId': _folder_ref(fid), 'ItemIds': _item_ids(ids), 'ReturnNewItemIds': True}))
    answers = _per_item(data)
    return [(i, err) for i, (_, err) in zip(ids, answers + [(None, 'no answer')] * (len(ids) - len(answers)))]


def _current_folders(s, ids, mf):
    """{id: folder dict} for the ids Exchange found (via the item's PR_PARENT_SOURCE_KEY), {id: error}."""
    by_key = {f['skey']: f for f in mf if f['skey']}
    found, errors = get_items(s, ids, (), extra=[PARENT_SOURCE_KEY])
    where = {}
    for i, it in found.items():
        f = by_key.get(_xval(it, PARENT_SOURCE_KEY['PropertyTag']))
        if f is None:
            errors[i] = 'folder not found'
        else:
            where[i] = f
    return where, errors


def _append_private(path, lines):
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    fd = os.open(path, os.O_WRONLY | os.O_APPEND | os.O_CREAT, 0o600)
    try:
        os.fchmod(fd, 0o600)
        os.write(fd, ''.join(json.dumps(x) + '\n' for x in lines).encode())
    finally:
        os.close(fd)


def delete(s, ids, log_path=None):
    """Soft delete: MoveItem to Deleted Items, nothing else. Logs {batch_id, ts, message_id, original_folder_id}
    per moved message to deleted.jsonl (0600) so `restore` can put it back."""
    log_path = log_path or _deleted_log()
    folders, _ = _all_folders(s)
    mf = mail_folders(folders)
    trash = next((f for f in mf if f['dist'] == 'deleteditems'), None)
    if trash is None:
        raise OwaError('no Deleted Items folder')
    where, errors = _current_folders(s, ids, mf)
    movable = []
    for i in dict.fromkeys(ids):
        if i in errors:
            continue
        if where[i]['id'] == trash['id']:
            errors[i] = 'already in Deleted Items'
        else:
            movable.append(i)
    batch = secrets.token_hex(6)
    ts = datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds')
    moved = []
    if movable:
        for i, err in _move_each(s, movable, trash['id']):
            if err:
                errors[i] = err
            else:
                moved.append(i)
        _append_private(log_path, [{'batch_id': batch, 'ts': ts, 'message_id': i,
                                    'original_folder_id': where[i]['id']} for i in moved])
    return {'batch_id': batch if moved else None, 'deleted': len(moved), 'ids': moved,
            'from_folders': {i: where[i]['name'] for i in moved},
            'errors': [{'id': i, 'error': e} for i, e in errors.items()]}


def _deleted_records(log_path):
    try:
        lines = log_path.read_text().splitlines()
    except FileNotFoundError:
        return []
    out = []
    for line in lines:
        try:
            out.append(json.loads(line))
        except ValueError:
            continue
    return out


def restore_targets(records, args):
    """[(message_id, original_folder_id)] for one batch id, or for message ids (latest record of each)."""
    if len(args) == 1 and any(r.get('batch_id') == args[0] for r in records):
        return [(r['message_id'], r['original_folder_id']) for r in records if r.get('batch_id') == args[0]]
    latest = {r.get('message_id'): r for r in records}
    missing = [a for a in args if a not in latest]
    if missing:
        raise UsageError(f'not a batch id or a message deleted by owa-mail: {", ".join(m[:16] for m in missing)}')
    return [(a, latest[a]['original_folder_id']) for a in dict.fromkeys(args)]


def restore(s, args, log_path=None):
    """Move messages deleted by `delete` back to the folders they came from (only if still in Deleted Items)."""
    targets = restore_targets(_deleted_records(log_path or _deleted_log()), args)
    folders, _ = _all_folders(s)
    mf = mail_folders(folders)
    names = {f['id']: f['name'] for f in mf}
    where, errors = _current_folders(s, [t[0] for t in targets], mf)
    groups = {}
    for mid, fid in targets:
        if mid in errors:
            continue
        if where[mid]['dist'] != 'deleteditems':
            errors[mid] = f'not in Deleted Items (now in {where[mid]["name"]})'
        elif fid not in names:
            errors[mid] = 'original folder no longer exists'
        else:
            groups.setdefault(fid, []).append(mid)
    restored = []
    for fid, mids in groups.items():
        for i, err in _move_each(s, mids, fid):
            if err:
                errors[i] = err
            else:
                restored.append({'id': i, 'folder': names[fid]})
    return {'restored': len(restored), 'messages': restored,
            'errors': [{'id': i, 'error': e} for i, e in errors.items()]}


# ---------------------------------------------------------------- drafts (SaveOnly; never sent from here)

def text_to_owa_html(text):
    """Plain text -> the HTML Outlook web's composer makes of it (same escaping as its own helper)."""
    if not text:
        return text
    for a, b in (('&', '&amp;'), ('<', '&lt;'), ('>', '&gt;'), ("'", '&#39;'), ('"', '&quot;')):
        text = text.replace(a, b)
    text = re.sub(r'^ ', '&nbsp;', text, flags=re.M)
    text = re.sub(r'\r?\n', '<br></div><div>', text)
    text = re.sub(r'\s\s', ' &nbsp;', text)
    return f'<div>{text}<br></div>'


def _addresses(addrs, flag):
    out = []
    for a in addrs or []:
        a = a.strip()
        if '@' not in a or any(c.isspace() for c in a):
            raise UsageError(f'{flag}: {a!r} is not an email address')
        out.append({'__type': 'EmailAddress:#Exchange', 'EmailAddress': a})
    return out


def _html_body(text):
    return {'__type': 'BodyContentType:#Exchange', 'BodyType': 'HTML', 'Value': text_to_owa_html(text)}


def _create_draft(s, item):
    data = s.call('CreateItem', _req('CreateItem', {
        'MessageDisposition': 'SaveOnly', 'ComposeOperation': 'newMail', 'SuppressMarkAsReadOnReplyOrForward': True,
        'SavedItemFolderId': {'__type': 'TargetFolderId:#Exchange',
                              'BaseFolderId': {'__type': 'DistinguishedFolderId:#Exchange', 'Id': 'drafts'}},
        'Items': [item]}))
    for it in response_items(data):
        for m in it.get('Items') or []:
            return (m.get('ItemId') or {}).get('Id')
    raise OwaError('CreateItem returned no draft')


def load_files(attach, inline_image):
    """Read --attach files and the --inline-image locally, before any request. Refuses missing files, non-files,
    files over 25 MB and an inline image that is not jpg/png (exit 2)."""
    out = []
    for path, inline in [(p, False) for p in attach or []] + ([(inline_image, True)] if inline_image else []):
        flag = '--inline-image' if inline else '--attach'
        p = Path(path)
        if not p.is_file():
            raise UsageError(f'{flag}: no such file: {path}')
        if p.stat().st_size > MAX_ATTACHMENT_BYTES:
            raise UsageError(f'{flag}: {p.name} is over 25 MB')
        if inline and p.suffix.lower() not in INLINE_IMAGE_TYPES:
            raise UsageError(f'{flag}: {p.name} must be a .jpg, .jpeg or .png image')
        ctype = INLINE_IMAGE_TYPES[p.suffix.lower()] if inline else (
            mimetypes.guess_type(p.name)[0] or 'application/octet-stream')
        try:
            data = p.read_bytes()
        except OSError as exc:
            raise UsageError(f'{flag}: {p.name}: {type(exc).__name__}') from None
        out.append({'name': p.name, 'content_type': ctype, 'data': data, 'inline': inline,
                    'cid': f'owamail_{secrets.token_hex(8)}' if inline else None})
    return out


def create_draft(s, to, cc, bcc, subject, body_text, files=()):
    """A new draft in Drafts. files (from load_files) are added to that draft with Outlook web's own
    CreateAttachmentFromLocalFile; an inline image is shown after the body text via <img src="cid:...">."""
    item = {'__type': 'Message:#Exchange', 'Subject': subject, 'Body': _html_body(body_text),
            'ToRecipients': _addresses(to, '--to')}
    if not item['ToRecipients']:
        raise UsageError('--to needs at least one address')
    if cc:
        item['CcRecipients'] = _addresses(cc, '--cc')
    if bcc:
        item['BccRecipients'] = _addresses(bcc, '--bcc')
    text_html = item['Body']['Value'] or ''

    def with_image(f, cid):
        return text_html + f'<div><img src="cid:{cid}" alt="{html.escape(f["name"])}" style="max-width:100%"></div>'
    for f in files:
        if f['inline']:
            item['Body']['Value'] = with_image(f, f['cid'])
    draft_id = _create_draft(s, item)
    out = {'draft_id': draft_id, 'folder': 'Drafts'}
    if not files:
        return out
    for f in files:
        att = {'__type': 'FileAttachment:#Exchange', 'Name': f['name'], 'ContentType': f['content_type'],
               'Content': base64.b64encode(f['data']).decode('ascii'), 'IsInline': f['inline']}
        if f['inline']:
            att['ContentId'] = f['cid']
        answers = response_items(s.call('CreateAttachmentFromLocalFile', _req('CreateAttachment', {
            'ParentItemId': {'__type': 'ItemId:#Exchange', 'Id': draft_id}, 'Attachments': [att],
            'RequireImageType': f['inline'], 'IncludeContentIdInResponse': f['inline'],
            'ClientSupportsIrm': False}), parent_id=draft_id))
        if f['inline']:
            # Exchange assigns its own ContentId; like Outlook web, point the body's img at the one it returned.
            cid = next((a.get('ContentId') for it in answers for a in (it.get('Attachments') or [])
                        if a.get('ContentId')), None)
            if not cid:
                raise OwaError(f'CreateAttachmentFromLocalFile returned no ContentId for the inline image '
                               f'(draft {draft_id})')
            _update(s, [draft_id], 'Body', {'Body': {'__type': 'BodyContentType:#Exchange', 'BodyType': 'HTML',
                                                     'Value': with_image(f, cid.strip('<>'))}})
    found, errors = get_items(s, [draft_id], ('Attachments',))
    if draft_id not in found:
        raise OwaError(f'draft {draft_id} not found after attaching ({errors.get(draft_id)})')
    out['attachments'] = _attachments(found[draft_id])
    return out


def create_reply(s, item_id, body_text, reply_all=False):
    """A reply (or reply-all) draft: Exchange quotes the original under the new text, as Outlook web does."""
    data = s.call('GetItem', _req('GetItem', {
        'ItemShape': {'__type': 'ItemResponseShape:#Exchange', 'BaseShape': 'IdOnly'},
        'ItemIds': _item_ids([item_id])}))
    ref = next((m.get('ItemId') for it in response_items(data) for m in (it.get('Items') or [])), None)
    if not ref:
        raise OwaError('message not found')
    item = {'__type': 'ReplyAllToItem:#Exchange' if reply_all else 'ReplyToItem:#Exchange',
            'ReferenceItemId': {'__type': 'ItemId:#Exchange', 'Id': ref.get('Id'), 'ChangeKey': ref.get('ChangeKey')},
            'NewBodyContent': _html_body(body_text)}
    return {'draft_id': _create_draft(s, item), 'folder': 'Drafts', 'reply_all': bool(reply_all)}


def _update(s, ids, field, item):
    data = s.call('UpdateItem', _req('UpdateItem', {
        'ItemChanges': [{'__type': 'ItemChange:#Exchange', 'ItemId': {'__type': 'ItemId:#Exchange', 'Id': i},
                         'Updates': [{'__type': 'SetItemField:#Exchange',
                                      'Path': {'__type': 'PropertyUri:#Exchange', 'FieldURI': field},
                                      'Item': {'__type': 'Message:#Exchange', **item}}]} for i in ids],
        'ConflictResolution': 'AlwaysOverwrite', 'MessageDisposition': 'SaveOnly',
        'SuppressReadReceipts': True}))
    response_items(data)
    return {'updated': len(ids), 'ids': list(ids)}


def set_flag(s, ids, flagged):
    return _update(s, ids, 'Flag', {'Flag': {'__type': 'FlagType:#Exchange',
                                             'FlagStatus': 'Flagged' if flagged else 'NotFlagged'}})


def set_read(s, ids, is_read):
    return _update(s, ids, 'IsRead', {'IsRead': bool(is_read)})


# ---------------------------------------------------------------- inbox rules

def _rule_call(s, action, data):
    res = s.call(action, {'__type': f'{action}Request:#Exchange', 'Header': header(), **data})
    if not res.get('WasSuccessful', False):
        raise OwaError(f'{action}: {res.get("ErrorMessage") or res.get("ErrorCode")}')
    return res


def _rules(s):
    res = _rule_call(s, 'GetInboxRule', {'UseServerRulesLoader': True})
    return ((res.get('InboxRuleCollection') or {}).get('InboxRules')) or []


def _rule_id(rule):
    ident = rule.get('Identity')
    return ident.get('RawIdentity') if isinstance(ident, dict) else ident


def rule_summary(rule):
    d = rule.get('Description') or {}
    return {'name': rule.get('Name'), 'id': _rule_id(rule), 'enabled': rule.get('Enabled'),
            'forwards_or_redirects': is_forwarding_rule(rule),
            'if': d.get('ConditionDescriptions') or [], 'then': d.get('ActionDescriptions') or [],
            'except': d.get('ExceptionDescriptions') or []}


def rules_list(s):
    return [rule_summary(r) for r in _rules(s)]


def _word_list(v):
    return [w for w in ([v] if isinstance(v, str) else (v or [])) if w]


def build_rule(name, folder_id, from_addr=None, subject_contains=None, mark_read=False):
    """from_addr / subject_contains: one string or a list (Exchange matches any word in the list)."""
    from_addr, subject_contains = _word_list(from_addr), _word_list(subject_contains)
    if bool(from_addr) == bool(subject_contains):
        raise UsageError('give exactly one of --from or --subject-contains (either may be repeated)')
    rule = {'Name': name, 'MoveToFolder': {'RawIdentity': folder_id}, 'StopProcessingRules': True}
    if from_addr:       # address-text match: Exchange rejects unresolvable recipients in a From condition
        rule['FromAddressContainsWords'] = from_addr
    else:
        rule['SubjectContainsWords'] = subject_contains
    if mark_read:
        rule['MarkAsRead'] = True
    return rule


def rules_add(s, name, move_to, from_addr=None, subject_contains=None, mark_read=False):
    rule = build_rule(name, resolve_folder(s, move_to), from_addr, subject_contains, mark_read)
    _rule_call(s, 'NewInboxRule', {'InboxRule': rule})
    made = [r for r in _rules(s) if r.get('Name') == name]
    return rule_summary(made[0]) if made else {'name': name}


def pick_rule_to_delete(rules, name_or_id):
    """The one rule matching name or id; refuses forwarding/redirecting rules and ambiguous names."""
    hits = [r for r in rules if _rule_id(r) == name_or_id] or \
           [r for r in rules if (r.get('Name') or '').casefold() == name_or_id.casefold()]
    if not hits:
        raise UsageError(f'no rule named {name_or_id!r}')
    if len(hits) > 1:
        raise UsageError(f'rule name {name_or_id!r} is ambiguous; use its id')
    if is_forwarding_rule(hits[0]):
        raise Refused('refusing to delete a rule that forwards or redirects mail')
    return hits[0]


def rules_delete(s, name_or_id):
    rule = pick_rule_to_delete(_rules(s), name_or_id)
    _rule_call(s, 'RemoveInboxRule', {'Identity': rule.get('Identity')})
    return {'deleted': rule.get('Name'), 'id': _rule_id(rule)}
