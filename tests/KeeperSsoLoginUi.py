"""Checks the hunter's Keeper sign-in helper against fake Commander login steps. Run: python KeeperSsoLoginUi.py"""
import json
import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'Modules'))
import KeeperSsoLogin  # noqa: E402
from keepercommander.auth import login_steps  # noqa: E402

SECRET = 'sso-token-' + 'x' * 64


class FakeSso(login_steps.LoginStepSsoToken):
    def __init__(self):
        self.token = None
        self.cancelled = False
        self.password = False

    def set_sso_token(self, token):
        self.token = token

    def login_with_password(self):
        self.password = True

    @property
    def is_cloud_sso(self):
        return True

    @property
    def is_provider_login(self):
        return False

    @property
    def login_name(self):
        return 'someone@example.com'

    @property
    def sso_login_url(self):
        return 'https://keepersecurity.com/api/rest/sso/saml/login/1?payload=abc'

    def cancel(self):
        self.cancelled = True


class FakeTwoFactor(login_steps.LoginStepTwoFactor):
    def __init__(self):
        super().__init__()
        info = login_steps.TwoFactorChannelInfo()
        info.channel_type = login_steps.TwoFactorChannel.Authenticator
        info.channel_uid = b'uid1'
        info.max_expiration = login_steps.TwoFactorDuration.Forever
        self.channels = [info]
        self.code = None

    def get_channels(self):
        return self.channels

    def get_channel_push_actions(self, channel_uid):
        return []

    def send_push(self, channel_uid, action):
        pass

    def send_code(self, channel_uid, code):
        self.code = code

    def resume(self):
        pass

    def cancel(self):
        pass


def make_channel(folder, answers):
    """A channel whose sleep drops the next queued answer into answer.json, as the page would."""
    queue = list(answers)
    ticks = [0.0]

    def clock():
        return ticks[0]

    def sleep(seconds):
        ticks[0] += seconds
        if queue:
            with open(os.path.join(folder, 'answer.json'), 'w', encoding='utf-8') as handle:
                json.dump(queue.pop(0), handle)

    return KeeperSsoLogin.SigninChannel(folder, 'n1', clock=clock, sleep=sleep, step_wait=30, total=60)


def read_state(folder):
    with open(os.path.join(folder, 'state.json'), encoding='utf-8') as handle:
        return handle.read()


def check(name, condition):
    print(('ok   ' if condition else 'FAIL ') + name)
    return bool(condition)


def main():
    results = []
    with tempfile.TemporaryDirectory() as folder:
        channel = make_channel(folder, [
            {'nonce': 'wrong', 'action': 'token', 'value': 'ignored-token-value'},
            {'nonce': 'n1', 'action': 'token', 'value': 'short'},
            {'nonce': 'n1', 'action': 'token', 'value': SECRET},
        ])
        ui = KeeperSsoLogin.build_login_ui(channel)
        step = FakeSso()
        ui.on_sso_redirect(step)
        state = read_state(folder)
        results.append(check('SSO token reaches Commander', step.token == SECRET))
        results.append(check('the token is never in state.json', SECRET not in state and 'ignored-token-value' not in state))
        results.append(check('the answer file is deleted', not os.path.exists(os.path.join(folder, 'answer.json'))))

    with tempfile.TemporaryDirectory() as folder:
        channel = make_channel(folder, [])
        ui = KeeperSsoLogin.build_login_ui(channel)
        step = FakeSso()
        ui_url = None
        try:
            ui.on_sso_redirect(step)
        except KeeperSsoLogin.SigninTimedOut:
            ui_url = json.loads(read_state(folder)).get('ssoUrl')
        results.append(check('no answer times out and shows the SSO link', ui_url == step.sso_login_url))

    with tempfile.TemporaryDirectory() as folder:
        channel = make_channel(folder, [{'nonce': 'n1', 'action': 'cancel'}])
        ui = KeeperSsoLogin.build_login_ui(channel)
        step = FakeSso()
        try:
            ui.on_sso_redirect(step)
            cancelled = False
        except KeeperSsoLogin.SigninCancelled:
            cancelled = True
        results.append(check('cancel stops the step', cancelled and step.cancelled))

    with tempfile.TemporaryDirectory() as folder:
        channel = make_channel(folder, [{'nonce': 'n1', 'action': 'code', 'channel': '0', 'value': '123456'}])
        ui = KeeperSsoLogin.build_login_ui(channel)
        step = FakeTwoFactor()
        ui.on_two_factor(step)
        state = read_state(folder)
        results.append(check('two-factor code reaches Commander', step.code == '123456'))
        results.append(check('two-factor is remembered for 30 days at most', step.duration == login_steps.TwoFactorDuration.Every30Days))
        results.append(check('the code is never in state.json', '123456' not in state))

    results.append(check('phone numbers are masked', KeeperSsoLogin.mask_phone('+1 (555) 123-9876') == '***9876'))
    results.append(check('errors drop token-like text', 'A' * 40 not in KeeperSsoLogin.safe_error(Exception('bad ' + 'A' * 40))))
    return 0 if all(results) else 1


if __name__ == '__main__':
    sys.exit(main())
