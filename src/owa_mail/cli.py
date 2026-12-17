"""owa-mail: list, read, sort, file and draft Microsoft 365 mail through Outlook web's own calls. Drafts are only
saved; nothing here sends mail (ask-send asks you on Telegram). One JSON doc on stdout."""
import argparse
import json
import sys

from . import approve, config, mail
from .browser import ProfileBusy
from .mail import UsageError
from .owa import LoginTimeout, Refused, SignedOut


class _Parser(argparse.ArgumentParser):
    def error(self, message):
        raise UsageError(message)


def _filters(sp):
    sp.add_argument('--folder', default=None, help='folder name, well-known name or id (default inbox)')
    sp.add_argument('--all-folders', action='store_true',
                    help='every mail folder incl. Sent Items and Archive (Deleted Items / Junk only via --folder)')
    sp.add_argument('--limit', type=int, default=25)
    sp.add_argument('--offset', type=int, default=0)
    sp.add_argument('--from', dest='from_text', help='sender address or name substring')
    sp.add_argument('--to', dest='to_text', help='recipient (to/cc/bcc) address or name substring')
    sp.add_argument('--since', help='YYYY-MM-DD, received on or after')
    sp.add_argument('--before', help='YYYY-MM-DD, received before')


def build_parser():
    p = _Parser(prog='owa-mail', description=__doc__)
    sub = p.add_subparsers(dest='cmd', required=True, parser_class=_Parser)
    sub.add_parser('login', help='open a visible browser so you can sign in to Outlook web (up to 10 minutes)')
    sub.add_parser('approve-listener', help='foreground: carry out your Telegram Send / Don\'t send taps')
    sub.add_parser('folders')
    lp = sub.add_parser('list')
    _filters(lp)
    lp.add_argument('--unread', action='store_true')
    sp = sub.add_parser('search')
    sp.add_argument('query')
    _filters(sp)
    hp = sub.add_parser('history')
    hp.add_argument('address')
    hp.add_argument('--since')
    hp.add_argument('--limit', type=int, default=500)
    tp = sub.add_parser('thread')
    tp.add_argument('id')
    tp.add_argument('--bodies', action='store_true')
    tp.add_argument('--max-chars', type=int, default=20000)
    rp = sub.add_parser('read')
    rp.add_argument('ids', nargs='+')
    rp.add_argument('--max-chars', type=int, default=20000)
    mp = sub.add_parser('move')
    mp.add_argument('ids', nargs='+')
    mp.add_argument('--to', required=True)
    for name in ('archive', 'flag', 'unflag', 'mark-read', 'mark-unread', 'delete'):
        sub.add_parser(name).add_argument('ids', nargs='+')
    sub.add_parser('restore').add_argument('ids', nargs='+', metavar='BATCH_ID_OR_ID')
    dp = sub.add_parser('draft')
    dp.add_argument('--to', nargs='+', required=True)
    dp.add_argument('--cc', nargs='+', default=[])
    dp.add_argument('--bcc', nargs='+', default=[])
    dp.add_argument('--subject', required=True)
    dp.add_argument('--body-file', required=True)
    dp.add_argument('--attach', nargs='+', default=[], metavar='FILE', help='file attachment(s), 25 MB max each')
    dp.add_argument('--inline-image', metavar='FILE', help='one jpg/png shown in the body after the text')
    yp = sub.add_parser('reply')
    yp.add_argument('id')
    yp.add_argument('--body-file', required=True)
    yp.add_argument('--all', action='store_true', help='reply-all')
    sub.add_parser('ask-send').add_argument('draft_id')
    fp = sub.add_parser('make-folder')
    fp.add_argument('name')
    fp.add_argument('--parent', default='inbox')
    rules = sub.add_parser('rules').add_subparsers(dest='rules_cmd', required=True, parser_class=_Parser)
    rules.add_parser('list')
    ra = rules.add_parser('add')
    ra.add_argument('--name', required=True)
    cond = ra.add_mutually_exclusive_group(required=True)
    cond.add_argument('--from', dest='from_addr', action='append')
    cond.add_argument('--subject-contains', action='append')
    ra.add_argument('--move-to', required=True)
    ra.add_argument('--mark-read', action='store_true')
    rules.add_parser('delete').add_argument('name_or_id')
    return p


def _body(path):
    try:
        return open(path, encoding='utf-8').read()
    except (OSError, UnicodeDecodeError) as exc:
        raise UsageError(f'--body-file: {type(exc).__name__}') from None


def _find(s, args, **kw):
    return mail.find_messages(s, folder=args.folder, limit=args.limit, offset=args.offset,
                              from_text=args.from_text, to_text=args.to_text, since=args.since,
                              before=args.before, all_folders=args.all_folders, **kw)


def run(args, s):
    c = args.cmd
    if c == 'folders':
        return {'folders': mail.list_folders(s)}
    if c in ('list', 'search'):
        where = 'all' if args.all_folders and not args.folder else (args.folder or 'inbox')
        if args.all_folders and args.folder:
            where = f'all+{args.folder}'
        if c == 'list':
            return {'folder': where, 'offset': args.offset, 'messages': _find(s, args, unread=args.unread)}
        return {'folder': where, 'query': args.query, 'offset': args.offset,
                'messages': _find(s, args, query=args.query)}
    if c == 'history':
        msgs = mail.history(s, args.address, args.since, args.limit)
        return {'address': args.address, 'count': len(msgs), 'messages': msgs}
    if c == 'thread':
        return mail.thread(s, args.id, args.bodies, args.max_chars)
    if c == 'read':
        return mail.read_messages(s, args.ids, args.max_chars)
    if c == 'delete':
        return mail.delete(s, args.ids)
    if c == 'restore':
        return mail.restore(s, args.ids)
    if c == 'draft':
        return mail.create_draft(s, args.to, args.cc, args.bcc, args.subject, args.body, args.files)
    if c == 'reply':
        return mail.create_reply(s, args.id, args.body, args.all)
    if c == 'ask-send':
        return approve.ask_send(s, args.draft_id)
    if c == 'move':
        return mail.move(s, args.ids, args.to)
    if c == 'archive':
        return mail.move(s, args.ids, 'archive')
    if c in ('flag', 'unflag'):
        return mail.set_flag(s, args.ids, c == 'flag')
    if c in ('mark-read', 'mark-unread'):
        return mail.set_read(s, args.ids, c == 'mark-read')
    if c == 'make-folder':
        return mail.make_folder(s, args.name, args.parent)
    if c == 'rules':
        if args.rules_cmd == 'list':
            return {'rules': mail.rules_list(s)}
        if args.rules_cmd == 'add':
            return mail.rules_add(s, args.name, args.move_to, args.from_addr, args.subject_contains,
                                  args.mark_read)
        return mail.rules_delete(s, args.name_or_id)
    raise UsageError(f'unknown command {c!r}')


def exit_code_for(exc):
    """(exit code, error JSON) for an exception."""
    if isinstance(exc, LoginTimeout):
        return 3, {'error': 'login_timed_out'}
    if isinstance(exc, SignedOut):
        return 3, {'error': 'signed_out'}
    if isinstance(exc, (UsageError, Refused, ProfileBusy, config.ConfigError)):
        return 2, {'error': str(exc)}
    return 1, {'error': f'{type(exc).__name__}: {str(exc).splitlines()[0] if str(exc) else ""}'.rstrip(': ')}


def approved_main(argv):
    """Hidden entry `_approved send|discard PID NONCE`, for a tap handler other than approve-listener (e.g. your
    agent's own Telegram plugin), run only on the human's tap. Prints {ok, result}; exit 0 ok, 2 refused, 3 signed out, 1 other failure. Never echoes the nonce."""
    if len(argv) != 3:
        doc, code = {'ok': False, 'result': 'usage: _approved send|discard PID NONCE'}, 2
    else:
        try:
            doc = approve.approved(*argv)
            code = 0 if doc.get('ok') else 2
        except SignedOut:
            doc, code = {'ok': False, 'result': 'signed_out'}, 3
        except Exception as exc:            # noqa: BLE001
            doc, code = {'ok': False, 'result': type(exc).__name__}, 1
    print(json.dumps(doc, ensure_ascii=False))
    return code


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv[:1] == ['_approved']:
        return approved_main(argv[1:])
    try:
        args = build_parser().parse_args(argv)
        if getattr(args, 'max_chars', 1) < 1:
            raise UsageError('--max-chars must be at least 1')
        if getattr(args, 'body_file', None):
            args.body = _body(args.body_file)
        if args.cmd == 'draft':
            args.files = mail.load_files(args.attach, args.inline_image)   # local checks before any request
        config.mail_url()                                                  # valid OWA_MAIL_URL before any browser
        if args.cmd == 'ask-send':
            config.tg_token()
            config.tg_chat_id()
        if args.cmd == 'login':
            from .owa import login
            login()
            out = {'ok': True}
        elif args.cmd == 'approve-listener':
            from .listener import listen
            try:
                listen()
            except KeyboardInterrupt:
                out = {'ok': True, 'stopped': True}
        else:
            from .owa import session
            with session() as s:
                out = run(args, s)
    except SystemExit:
        raise
    except BaseException as exc:            # noqa: BLE001 - every failure becomes one JSON line
        if isinstance(exc, KeyboardInterrupt):
            raise
        code, doc = exit_code_for(exc)
        print(json.dumps(doc))
        return code
    print(json.dumps(out, indent=1, ensure_ascii=False))
    return 0


if __name__ == '__main__':
    sys.exit(main())
