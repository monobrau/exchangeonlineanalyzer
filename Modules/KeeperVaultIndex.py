"""Write a local index of Keeper admin records. Titles, folders, and logins only."""
import argparse
import json
import logging
import os
import re
import sys

from keepercommander.__main__ import get_params_from_config
from keepercommander.commands.utils import LoginCommand
from keepercommander.subfolder import find_folders, get_folder_path
from keepercommander.vault import KeeperRecord

# Superset of the PowerShell classifier. Records that do not match are not written.
INTEREST = re.compile(
    r'(?i)(?:river[\s\-_]*run|riverrun|(?:^|[^a-z0-9])rrc(?:[^a-z0-9]|$)|rradmin|rr[\s\-_]+admin'
    r'|break[\s\-_]*glass|global[\s\-_]*admin|globaladmin|(?:^|[^a-z0-9])ga(?:[^a-z0-9]|$)'
    r'|tenant[\s\-_]+admin|m365[\s\-_]+admin|office[\s\-_]*365[\s\-_]+admin|o365[\s\-_]+admin'
    r'|microsoft[\s\-_]*365|office[\s\-_]*365|office365|(?:^|[^a-z0-9])(?:m365|o365|365)(?:[^a-z0-9]|$)'
    r'|global[\s\-_]+administrator)'
)


def write_status(path, ok, error, count):
    payload = {'ok': bool(ok), 'error': error or '', 'count': int(count)}
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8', newline='\n') as handle:
        json.dump(payload, handle)
    os.replace(tmp, path)


def record_secret(record, field_type):
    direct = getattr(record, field_type, None)
    if isinstance(direct, str) and direct.strip():
        return direct
    getter = getattr(record, 'get_typed_field', None)
    if not getter:
        return ''
    field = getter(field_type)
    if not field or not getattr(field, 'value', None):
        return ''
    value = field.value[0]
    if isinstance(value, str):
        return value
    return ''


def record_login(record):
    return record_secret(record, 'login').strip()


def record_password(record):
    return record_secret(record, 'password')


def record_totp_url(record):
    direct = getattr(record, 'totp', None)
    if isinstance(direct, str) and direct.strip():
        return direct.strip()
    pools = []
    for name in ('fields', 'custom'):
        pool = getattr(record, name, None)
        if pool:
            pools.extend(pool)
    for field in pools:
        if getattr(field, 'type', None) not in ('oneTimeCode', 'otp'):
            continue
        values = getattr(field, 'value', None) or []
        if not values:
            continue
        value = values[0]
        if isinstance(value, str) and value.strip():
            return value.strip()
    return ''


def record_totp_code(record):
    url = record_totp_url(record)
    if not url:
        return ''
    if not url.lower().startswith('otpauth:'):
        url = 'otpauth://totp/?secret=' + url
    from keepercommander.record import get_totp_code
    import time
    code, remain, _total = get_totp_code(url) or ('', 0, 30)
    if code and isinstance(remain, int) and remain < 5:
        time.sleep(remain + 1)
        code, _remain, _total = get_totp_code(url) or ('', 0, 30)
    return code or ''


def record_folder(params, record_uid):
    paths = []
    for folder_uid in find_folders(params, record_uid):
        path = get_folder_path(params, folder_uid) or ''
        path = path.strip()
        if path and path not in paths:
            paths.append(path)
    return ' || '.join(paths)


def write_index(params, out_path, status_path):
    """Write the admin-record index from a signed-in, synced Commander session."""
    rows = []
    for record_uid in list(params.record_cache or {}):
        record = KeeperRecord.load(params, record_uid)
        if not record or not record.title:
            continue
        folder = record_folder(params, record_uid)
        if not INTEREST.search(record.title) and not INTEREST.search(folder):
            continue
        rows.append({
            'uid': record.record_uid,
            'title': record.title,
            'folder': folder,
            'login': record_login(record),
            'hasPassword': bool(record_password(record)),
            'hasTotp': bool(record_totp_url(record)),
        })
    rows.sort(key=lambda row: ((row.get('folder') or '').lower(), (row.get('title') or '').lower()))
    tmp = out_path + '.tmp'
    with open(tmp, 'w', encoding='utf-8-sig', newline='\n') as handle:
        json.dump({'records': rows}, handle)
    os.replace(tmp, out_path)
    write_status(status_path, True, '', len(rows))
    return len(rows)


def keeper_session():
    params = get_params_from_config(None, False, None)
    params.batch_mode = True
    user = params.user or ''
    if not user and isinstance(params.config, dict):
        user = params.config.get('user') or ''
    if not user:
        return None
    held_out = sys.stdout
    held_err = sys.stderr
    sys.stdout = open(os.devnull, 'w', encoding='utf-8')
    sys.stderr = open(os.devnull, 'w', encoding='utf-8')
    try:
        LoginCommand().execute(
            params,
            email=user,
            password=params.password,
            new_login=False,
            skip_sync=False,
            show_help=False,
        )
    finally:
        sys.stdout.close()
        sys.stderr.close()
        sys.stdout = held_out
        sys.stderr = held_err
    if not params.session_token:
        return None
    return params


def main():
    logging.disable(logging.CRITICAL)
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument('--out')
    parser.add_argument('--status')
    parser.add_argument('--passwords-file')
    parser.add_argument('--signin-file')
    args = parser.parse_args()

    try:
        secret_file = args.passwords_file or args.signin_file
        if secret_file:
            params = keeper_session()
            if not params:
                return 2
            wanted = []
            with open(secret_file, encoding='utf-8') as handle:
                for line in handle:
                    uid = line.strip()
                    if uid and uid not in wanted:
                        wanted.append(uid)
            payload = []
            for uid in wanted[:500]:
                record = KeeperRecord.load(params, uid)
                if not record or not record.title:
                    continue
                folder = record_folder(params, uid)
                if not INTEREST.search(record.title) and not INTEREST.search(folder):
                    continue
                item = {
                    'recordUid': record.record_uid,
                    'login': record_login(record),
                    'password': record_password(record),
                }
                if args.signin_file:
                    item['code'] = record_totp_code(record)
                    item['totp'] = record_totp_url(record)
                payload.append(item)
            json.dump({'records': payload}, sys.stdout, ensure_ascii=False)
            return 0

        if not args.out or not args.status:
            return 1
        params = keeper_session()
        if not params:
            write_status(args.status, False, 'keeper-not-signed-in', 0)
            return 2

        write_index(params, args.out, args.status)
        return 0
    except Exception:
        try:
            write_status(args.status, False, 'keeper-sync-failed', 0)
        except Exception:
            pass
        return 1


if __name__ == '__main__':
    sys.exit(main())
