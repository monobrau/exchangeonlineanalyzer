"""Sign Keeper Commander back in from the hunter page.

Runs in the background so the web runner never waits on it. Each login prompt is written to
state.json in the sign-in folder, and the page's answer comes back in answer.json. The answer file
is read and deleted at once. Tokens, codes, and passwords are never written to the state file or
any log. On success the session is saved the way Commander saves it (config.json with the clone
code and device token), stay-logged-in is turned on when allowed, and the vault index is rebuilt.
"""
import argparse
import json
import logging
import os
import re
import subprocess
import sys
import time
from datetime import datetime, timedelta, timezone

STEP_WAIT_SECONDS = 15 * 60
TOTAL_SECONDS = 30 * 60
POLL_SECONDS = 0.5
FINAL_STEPS = ('done', 'error', 'cancelled')
STAY_LOGGED_IN = timedelta(days=30)


class SigninCancelled(Exception):
    pass


class SigninTimedOut(Exception):
    pass


def utc_now():
    return datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')


def mask_phone(phone):
    text = str(phone or '').strip()
    digits = re.sub(r'\D', '', text)
    if len(digits) < 4:
        return ''
    return '***' + digits[-4:]


def safe_error(exc):
    """A short message for the page. Long token-like runs are cut out."""
    text = str(exc or '').strip() or exc.__class__.__name__
    text = re.sub(r'[A-Za-z0-9_\-+/=]{32,}', '[hidden]', text)
    text = ' '.join(text.split())
    return text[:240]


class SigninChannel:
    """State out to the page, answers in from the page, through two files."""

    def __init__(self, state_dir, nonce, clock=time.monotonic, sleep=time.sleep,
                 step_wait=STEP_WAIT_SECONDS, total=TOTAL_SECONDS):
        self.state_dir = state_dir
        self.nonce = nonce
        self.state_path = os.path.join(state_dir, 'state.json')
        self.answer_path = os.path.join(state_dir, 'answer.json')
        self.clock = clock
        self.sleep = sleep
        self.step_wait = step_wait
        self.deadline = clock() + total
        self.started = utc_now()
        self.note = ''
        self.last = {}

    def write_state(self, step, **fields):
        payload = {
            'nonce': self.nonce,
            'pid': os.getpid(),
            'step': step,
            'startedUtc': self.started,
            'updatedUtc': utc_now(),
        }
        if self.note and 'note' not in fields:
            payload['note'] = self.note
        payload.update({k: v for k, v in fields.items() if v is not None})
        self.last = payload
        tmp = self.state_path + '.tmp'
        with open(tmp, 'w', encoding='utf-8', newline='\n') as handle:
            json.dump(payload, handle)
        os.replace(tmp, self.state_path)

    def take_answer(self):
        try:
            with open(self.answer_path, encoding='utf-8-sig') as handle:
                raw = handle.read()
        except OSError:
            return None
        try:
            os.remove(self.answer_path)
        except OSError:
            pass
        try:
            answer = json.loads(raw)
        except ValueError:
            return None
        finally:
            raw = None
        if not isinstance(answer, dict) or answer.get('nonce') != self.nonce:
            return None
        return answer

    def wait_answer(self, actions):
        """Block this helper (never the web runner) until the page answers with one of the actions."""
        step_deadline = min(self.deadline, self.clock() + self.step_wait)
        while True:
            answer = self.take_answer()
            if answer is not None:
                action = str(answer.get('action') or '')
                if action == 'cancel':
                    raise SigninCancelled()
                if action in actions:
                    return answer
            if self.clock() >= step_deadline:
                raise SigninTimedOut()
            self.sleep(POLL_SECONDS)


def build_login_ui(channel):
    from keepercommander.auth import login_steps

    approval = login_steps.DeviceApprovalChannel
    tfa = login_steps.TwoFactorChannel
    push_action = login_steps.TwoFactorPushAction
    duration = login_steps.TwoFactorDuration

    tfa_labels = {
        tfa.Authenticator: 'Authenticator app code',
        tfa.TextMessage: 'Text message code',
        tfa.DuoSecurity: 'Duo Security',
        tfa.RSASecurID: 'RSA SecurID code',
        tfa.KeeperDNA: 'Keeper DNA (watch)',
        tfa.Backup: 'Backup code',
    }
    tfa_push = {
        tfa.TextMessage: push_action.TextMessage,
        tfa.DuoSecurity: push_action.DuoPush,
        tfa.KeeperDNA: push_action.KeeperDna,
    }

    class FileLoginUi(login_steps.LoginUi):
        def on_sso_redirect(self, step):
            while True:
                channel.write_state(
                    'sso',
                    ssoUrl=step.sso_login_url,
                    cloud=bool(step.is_cloud_sso),
                    user=step.login_name or '',
                    message='Open the Keeper SSO link, sign in, then click "Copy login token" on the Keeper page and paste it below.',
                )
                try:
                    answer = channel.wait_answer(('token', 'use_password'))
                except SigninCancelled:
                    step.cancel()
                    raise
                if answer.get('action') == 'use_password':
                    channel.note = ''
                    step.login_with_password()
                    return
                token = str(answer.get('value') or '').strip()
                answer = None
                if len(token) < 10:
                    channel.note = 'That does not look like a Keeper login token. Copy it again from the Keeper page.'
                    continue
                channel.note = ''
                channel.write_state('working', message='Checking the SSO token with Keeper.')
                step.set_sso_token(token)
                token = None
                return

        def on_sso_data_key(self, step):
            options = [
                {'id': 'keeper_push', 'label': 'Send a Keeper push to my other signed-in device', 'kind': 'push'},
                {'id': 'admin_approval', 'label': 'Ask a Keeper admin to approve this server', 'kind': 'push'},
            ]
            channel.write_state(
                'data_key',
                options=options,
                message='Keeper needs this server approved before it can open the vault. Pick a way to approve it, approve it, then click Continue.',
            )
            try:
                answer = channel.wait_answer(('push', 'resume'))
            except SigninCancelled:
                step.cancel()
                raise
            if answer.get('action') == 'resume':
                channel.note = ''
                channel.write_state('working', message='Checking whether the server is approved.')
                step.resume()
                return
            which = str(answer.get('channel') or '')
            try:
                if which == 'admin_approval':
                    step.request_data_key(login_steps.DataKeyShareChannel.AdminApproval)
                    channel.note = 'Approval requested from the Keeper admin. Once it is approved, click Continue.'
                else:
                    step.request_data_key(login_steps.DataKeyShareChannel.KeeperPush)
                    channel.note = 'Push sent. Approve it on your device, then click Continue.'
            except Exception as exc:
                channel.note = 'Keeper did not accept that request: ' + safe_error(exc)

        def on_device_approval(self, step):
            options = [
                {'id': 'keeper_push', 'label': 'Keeper push to my other signed-in device', 'kind': 'push'},
                {'id': 'email', 'label': 'Email me a code', 'kind': 'push_code'},
                {'id': 'two_factor', 'label': 'Two-factor code', 'kind': 'push_code'},
            ]
            channel.write_state(
                'device_approval',
                options=options,
                user=step.username or '',
                message='Keeper wants to approve this server as a device. Send a push or code, approve it or paste the code, then click Continue.',
            )
            try:
                answer = channel.wait_answer(('push', 'code', 'resume'))
            except SigninCancelled:
                step.cancel()
                raise
            action = answer.get('action')
            which = {
                'keeper_push': approval.KeeperPush,
                'email': approval.Email,
                'two_factor': approval.TwoFactor,
            }.get(str(answer.get('channel') or ''), approval.KeeperPush)
            try:
                if action == 'resume':
                    channel.note = ''
                    channel.write_state('working', message='Checking whether the server is approved.')
                    step.resume()
                elif action == 'push':
                    step.send_push(which)
                    channel.note = 'Sent. Approve it, or paste the code, then click Continue.'
                else:
                    code = str(answer.get('value') or '').strip()
                    answer = None
                    if which == approval.KeeperPush:
                        which = approval.Email
                    channel.write_state('working', message='Checking the code with Keeper.')
                    step.send_code(which, code)
                    code = None
                    channel.note = ''
            except Exception as exc:
                channel.note = 'Keeper did not accept that: ' + safe_error(exc)

        def on_two_factor(self, step):
            channels = list(step.get_channels() or [])
            options = []
            usable = []
            for item in channels:
                kind = getattr(item, 'channel_type', None)
                if kind not in tfa_labels:
                    continue
                label = tfa_labels[kind]
                name = str(getattr(item, 'channel_name', '') or '').strip()
                phone = mask_phone(getattr(item, 'phone', ''))
                extra = ' '.join(x for x in (name, phone) if x)
                usable.append(item)
                options.append({
                    'id': str(len(usable) - 1),
                    'label': label + (f' ({extra})' if extra else ''),
                    'kind': 'push_code' if kind in tfa_push else 'code',
                })
            if not usable:
                channel.write_state('error', message='Keeper asks for a two-factor method this page cannot handle (for example a security key). Sign in once over SSH with: keeper shell')
                step.cancel()
                return
            channel.write_state(
                'two_factor',
                options=options,
                message='Keeper asks for a two-factor code. Pick the method, send a push if needed, and enter the code.',
            )
            try:
                answer = channel.wait_answer(('push', 'code'))
            except SigninCancelled:
                step.cancel()
                raise
            try:
                index = int(str(answer.get('channel') or '0'))
            except ValueError:
                index = 0
            if index < 0 or index >= len(usable):
                index = 0
            item = usable[index]
            kind = getattr(item, 'channel_type', None)
            try:
                if answer.get('action') == 'push':
                    if kind not in tfa_push:
                        channel.note = 'That method has no push. Enter the code instead.'
                        return
                    step.send_push(item.channel_uid, tfa_push[kind])
                    channel.note = 'Sent. Enter the code when it arrives.' if kind == tfa.TextMessage else 'Sent. Approve it, then enter the code if one is shown.'
                    return
                code = str(answer.get('value') or '').strip()
                answer = None
                limit = getattr(item, 'max_expiration', duration.EveryLogin)
                try:
                    step.duration = duration(min(int(limit), int(duration.Every30Days)))
                except Exception:
                    pass
                channel.write_state('working', message='Checking the code with Keeper.')
                step.send_code(item.channel_uid, code)
                code = None
                channel.note = ''
            except Exception as exc:
                channel.note = 'Keeper did not accept that code: ' + safe_error(exc)

        def on_password(self, step):
            channel.write_state(
                'password',
                user=step.username or '',
                message='Keeper asks for the master password for this account.',
            )
            try:
                answer = channel.wait_answer(('password',))
            except SigninCancelled:
                step.cancel()
                raise
            secret = str(answer.get('value') or '')
            answer = None
            channel.write_state('working', message='Checking the password with Keeper.')
            try:
                step.verify_password(secret)
                channel.note = ''
            except Exception:
                channel.note = 'Keeper did not accept that password.'
            finally:
                secret = None

    return FileLoginUi()


def read_login_settings(params):
    """Stay-logged-in, this account's logout timer, and the Keeper admin cap, from the account summary."""
    from google.protobuf.json_format import MessageToDict
    from keepercommander.loginv3 import LoginV3API

    summary = MessageToDict(LoginV3API.accountSummary(params))
    settings = summary.get('settings') or {}
    timer_ms = settings.get('logoutTimer')
    device = timedelta(milliseconds=int(timer_ms)) if timer_ms else timedelta(hours=1)
    cap = None
    enforcements = summary.get('Enforcements') or summary.get('enforcements') or {}
    for item in enforcements.get('longs') or []:
        if item.get('key') == 'logout_timer_desktop' and item.get('value'):
            cap = timedelta(minutes=int(item.get('value')))
    return bool(settings.get('persistentLogin')), device, cap


def stay_logged_in(params):
    """Turn on stay-logged-in for this server so later lookups resume without SSO. Best effort."""
    from keepercommander.loginv3 import LoginV3API
    from keepercommander.commands.utils import ThisDeviceCommand
    from keepercommander.commands.helpers.timeout import get_timeout_setting_from_delta

    result = {'persistentLogin': False, 'restricted': False, 'timeoutDays': None, 'changed': []}
    if ThisDeviceCommand.is_persistent_login_disabled(params):
        result['restricted'] = True
        return result
    try:
        persistent, device, cap = read_login_settings(params)
    except Exception:
        persistent, device, cap = False, timedelta(hours=1), None
    if not persistent:
        LoginV3API.set_user_setting(params, 'persistent_login', '1')
        result['changed'].append('persistent_login')
    try:
        if LoginV3API.register_encrypted_data_key_for_device(params):
            result['changed'].append('device_data_key')
    except Exception:
        pass
    if device < STAY_LOGGED_IN:
        try:
            LoginV3API.set_user_setting(params, 'logout_timer', get_timeout_setting_from_delta(STAY_LOGGED_IN))
            result['changed'].append('logout_timer')
            device = STAY_LOGGED_IN
        except Exception:
            pass
    effective = min(device, cap) if cap else device
    result['persistentLogin'] = True
    result['timeoutDays'] = round(effective.total_seconds() / 86400, 2)
    if cap:
        result['adminCapDays'] = round(cap.total_seconds() / 86400, 2)
    return result


def refresh_index(params, args):
    """Rebuild the vault index the normal way (a new Commander process), else from this session."""
    script = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'KeeperVaultIndex.py')
    mode = 'commander'
    code = None
    try:
        done = subprocess.run(
            [sys.executable, '-u', script, '--out', args.index, '--status', args.status],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            timeout=600, check=False,
        )
        code = done.returncode
    except Exception:
        code = None
    if code != 0:
        mode = 'this-session'
        sys.path.insert(0, os.path.dirname(script))
        import KeeperVaultIndex
        from keepercommander.sync_down import sync_down
        sync_down(params)
        KeeperVaultIndex.write_index(params, args.index, args.status)
    count = 0
    try:
        with open(args.status, encoding='utf-8-sig') as handle:
            count = int(json.load(handle).get('count') or 0)
    except Exception:
        count = 0
    return {'indexMode': mode, 'count': count, 'resumedInNewProcess': code == 0}


def run(args):
    channel = SigninChannel(args.state_dir, args.nonce)
    channel.write_state('starting', message='Starting Keeper Commander.')
    try:
        from keepercommander import api
        from keepercommander.__main__ import get_params_from_config

        params = get_params_from_config(None, False, None)
        user = params.user or ''
        if not user and isinstance(params.config, dict):
            user = params.config.get('user') or ''
        if not user:
            channel.write_state('error', message='Keeper Commander has no saved account on this server. Sign in once over SSH with: keeper shell')
            return 1
        params.user = user
        channel.write_state('working', user=user, message='Asking Keeper how to sign in.')
        api.login(params, new_login=False, login_ui=build_login_ui(channel))
        if not params.session_token:
            channel.write_state('cancelled', message='Keeper sign-in stopped before it finished.')
            return 1
        result = {}
        if args.stay:
            channel.note = ''
            channel.write_state('working', message='Signed in. Turning on stay logged in for this server.')
            try:
                result.update(stay_logged_in(params))
            except Exception as exc:
                result['stayError'] = safe_error(exc)
        channel.note = ''
        channel.write_state('working', message='Signed in. Rebuilding the Keeper list.')
        result.update(refresh_index(params, args))
        try:
            os.remove(args.stamp)
        except OSError:
            pass
        message = f"Keeper vault reconnected. The Keeper list has {result.get('count', 0)} admin records."
        if result.get('restricted'):
            message += ' Stay logged in is blocked by Keeper admin policy, so this sign-in will be needed again when the session ends.'
        elif not result.get('resumedInNewProcess'):
            message += ' New Commander processes could not reuse the session, so password fill may still ask for a sign-in.'
        channel.write_state('done', message=message, result=result)
        return 0
    except SigninCancelled:
        channel.write_state('cancelled', message='Keeper sign-in cancelled.')
        return 1
    except SigninTimedOut:
        channel.write_state('error', message='Keeper sign-in timed out waiting for an answer. Click Reconnect Keeper vault to start again.')
        return 1
    except KeyboardInterrupt:
        channel.write_state('cancelled', message='Keeper sign-in cancelled.')
        return 1
    except Exception as exc:
        channel.write_state('error', message='Keeper sign-in failed: ' + safe_error(exc))
        return 1


def main(argv=None):
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument('--state-dir', required=True)
    parser.add_argument('--nonce', required=True)
    parser.add_argument('--index', required=True)
    parser.add_argument('--status', required=True)
    parser.add_argument('--stamp', required=True)
    parser.add_argument('--stay', action='store_true')
    args = parser.parse_args(argv)
    logging.disable(logging.CRITICAL)
    sys.stdout = open(os.devnull, 'w', encoding='utf-8')
    sys.stderr = open(os.devnull, 'w', encoding='utf-8')
    sys.stdin = open(os.devnull, 'r', encoding='utf-8')
    return run(args)


if __name__ == '__main__':
    sys.exit(main())
