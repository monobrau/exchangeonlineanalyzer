import { createHmac } from 'node:crypto';
import { spawn } from 'node:child_process';
import { existsSync } from 'node:fs';
import { mkdir, mkdtemp, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const CLIENT_ID = '14d82eec-204b-4c2f-b7e8-296a70dab67e';

function redact(value) {
    return String(value || '')
        .replace(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/gi, '[account]')
        .replace(/\s+/g, ' ')
        .trim()
        .slice(0, 400);
}

function readStdin() {
    return new Promise((resolve, reject) => {
        const chunks = [];
        process.stdin.on('data', (chunk) => chunks.push(chunk));
        process.stdin.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')));
        process.stdin.on('error', reject);
    });
}

function browserPath() {
    const candidates = [
        join(process.env.PROGRAMFILES || '', 'Google', 'Chrome', 'Application', 'chrome.exe'),
        join(process.env['PROGRAMFILES(X86)'] || '', 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
        join(process.env.PROGRAMFILES || '', 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
        '/usr/bin/google-chrome',
        '/usr/bin/google-chrome-stable',
        '/usr/bin/chromium',
        '/usr/bin/chromium-browser',
        '/usr/bin/microsoft-edge',
        '/usr/bin/microsoft-edge-stable'
    ];
    return candidates.find((path) => path && exists(path));
}

function exists(path) {
    try {
        return existsSync(path);
    } catch {
        return false;
    }
}

function connect(url) {
    const ws = new WebSocket(url);
    let nextId = 0;
    const pending = new Map();
    const listeners = [];
    const ready = new Promise((resolve, reject) => {
        ws.addEventListener('open', () => resolve());
        ws.addEventListener('error', () => reject(new Error('The hidden browser could not be controlled.')));
    });
    ws.addEventListener('message', (event) => {
        const message = JSON.parse(event.data);
        if (message.id && pending.has(message.id)) {
            const { resolve, reject } = pending.get(message.id);
            pending.delete(message.id);
            if (message.error) reject(new Error(redact(message.error.message)));
            else resolve(message.result || {});
            return;
        }
        if (message.method) {
            for (const listener of listeners) listener(message);
        }
    });
    return {
        ready,
        on(listener) { listeners.push(listener); },
        send(method, params = {}, sessionId) {
            const id = ++nextId;
            return new Promise((resolve, reject) => {
                pending.set(id, { resolve, reject });
                const payload = { id, method, params };
                if (sessionId) payload.sessionId = sessionId;
                ws.send(JSON.stringify(payload));
            });
        },
        close() { try { ws.close(); } catch {} }
    };
}

async function launchBrowser(pidFile) {
    const executable = browserPath();
    if (!executable) throw new Error('No local browser is available for the hidden sign-in.');
    const profile = await mkdtemp(join(tmpdir(), 'eoa-ms-login-'));
    const args = [
        '--headless=new',
        '--disable-gpu',
        '--no-first-run',
        '--no-default-browser-check',
        '--disable-blink-features=AutomationControlled',
        '--disable-features=WebAuthentication',
        '--remote-debugging-port=0',
        '--remote-allow-origins=*',
        `--user-data-dir=${profile}`,
        '--window-size=1280,900',
        '--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
        'about:blank'
    ];
    if (process.platform !== 'win32') args.splice(1, 0, '--no-sandbox', '--disable-dev-shm-usage');
    const child = spawn(executable, args, { stdio: ['ignore', 'pipe', 'pipe'] });
    await writeFile(pidFile, String(child.pid), 'utf8');
    let buffer = '';
    const port = await new Promise((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('The hidden browser did not start.')), 20000);
        const take = (chunk) => {
            buffer += chunk.toString();
            const match = buffer.match(/DevTools listening on ws:\/\/127\.0\.0\.1:(\d+)\//);
            if (match) {
                clearTimeout(timer);
                resolve(Number(match[1]));
            }
            if (buffer.length > 200000) buffer = buffer.slice(-2000);
        };
        child.stdout.on('data', take);
        child.stderr.on('data', take);
        child.on('exit', () => {
            clearTimeout(timer);
            reject(new Error('The hidden browser exited.'));
        });
    });
    child.stdout.removeAllListeners('data');
    child.stderr.removeAllListeners('data');
    child.stdout.on('data', () => {});
    child.stderr.on('data', () => {});
    child.removeAllListeners('exit');
    return { child, profile, port };
}

// Page-side sources use String.raw so regex escapes such as \b reach the page intact
// (a plain template literal turns \b into a backspace character).
const PAGE_HELPERS = String.raw`
    const visible = (el) => {
        if (!el) return false;
        const style = getComputedStyle(el);
        if (style.display === 'none' || style.visibility === 'hidden') return false;
        return el.getClientRects().length > 0;
    };
    const shown = (el) => {
        if (!el || el.nodeType !== 1) return false;
        const style = getComputedStyle(el);
        if (style.display === 'none' || style.visibility === 'hidden' || Number(style.opacity) === 0) return false;
        const rect = el.getBoundingClientRect();
        return rect.width >= 8 && rect.height >= 8;
    };
    const label = (el) => {
        const labelled = el.getAttribute && el.getAttribute('aria-labelledby');
        let fromIds = '';
        if (labelled) {
            const root = el.getRootNode && el.getRootNode();
            fromIds = labelled.split(/\s+/).map((id) => {
                const node = (root && root.getElementById && root.getElementById(id)) || document.getElementById(id);
                return node ? (node.innerText || node.textContent || '') : '';
            }).join(' ');
        }
        const own = el.tagName === 'INPUT' ? (/^(button|submit)$/i.test(el.type) ? el.value : '') : (el.innerText || el.textContent);
        return (((el.getAttribute && el.getAttribute('aria-label')) || fromIds || own || (el.getAttribute && el.getAttribute('title')) || '') + '').replace(/\s+/g, ' ').trim();
    };
    const walk = (root, out) => {
        if (!root || !root.querySelectorAll) return;
        for (const el of root.querySelectorAll('*')) {
            out.push(el);
            if (el.shadowRoot) walk(el.shadowRoot, out);
        }
    };
    const everything = () => { const out = []; walk(document, out); return out; };
    const CLICKABLE = 'button, a, [role="button"], [role="link"], [role="option"], [role="menuitem"], [role="radio"], input[type="button"], input[type="submit"], [data-value], [tabindex]:not([tabindex="-1"])';
    const bad = /passkey|security key|fingerprint|\bface\b|\btext\b|\bsms\b|\bcall\b|\bpin\b|windows hello|approve a request/i;
    const badValue = (value) => /^(FidoKey|OneWaySMS|TwoWayVoice\w*|PhoneAppNotification|CompanionAppsNotification)$/i.test(value || '');
    const valueOf = (el) => (el.getAttribute && el.getAttribute('data-value')) || '';
    const codeName = (name) => /^use a verification code\b/i.test(name) && !bad.test(name);
    const passwordName = (name) => /^use (my|your) password\b/i.test(name) && !bad.test(name);
    const otherName = (name) => /^(show more verification methods|other ways to sign in|sign in another way|i can.?t use my .*authenticator|can.?t use my .*authenticator|use (another|a different) (verification )?(option|method))/i.test(name) && !bad.test(name);
    const ownName = (el) => {
        if (!el || el.nodeType !== 1) return '';
        if (el.tagName === 'INPUT') return ((/^(button|submit)$/i.test(el.type) ? el.value : '') || '').replace(/\s+/g, ' ').trim();
        const aria = ((el.getAttribute && el.getAttribute('aria-label')) || '').replace(/\s+/g, ' ').trim();
        const direct = [...(el.childNodes || [])].filter((node) => node.nodeType === 3).map((node) => node.textContent || '').join(' ').replace(/\s+/g, ' ').trim();
        const inner = ((el.innerText || el.textContent || '') + '').replace(/\s+/g, ' ').trim();
        return [aria, direct, inner].filter(Boolean).sort((a, b) => a.length - b.length)[0] || '';
    };
    const isCode = (el) => valueOf(el) === 'PhoneAppOTP' || (codeName(ownName(el)) && !badValue(valueOf(el)));
    const isPassword = (el) => valueOf(el) === 'Password' || (passwordName(ownName(el)) && !badValue(valueOf(el)));
    const signature = () => {
        const all = everything();
        const heading = all.find((el) => el.matches && el.matches('h1, #loginHeader, [role="heading"]') && visible(el));
        const inputs = all.filter((el) => el.tagName === 'INPUT' && shown(el)).map((el) => (el.type || 'text') + ':' + (el.name || '') + (el.disabled ? ':off' : ''));
        const clicks = all.filter((el) => el.matches && el.matches(CLICKABLE) && shown(el)).map((el) => label(el).slice(0, 40) + (el.disabled || el.getAttribute('aria-disabled') === 'true' ? ':off' : '')).slice(0, 16);
        const busy = all.filter((el) => el.matches && el.matches('[role="progressbar"], progress, [aria-busy="true"]') && visible(el)).length;
        return [location.host + location.pathname + location.hash, (heading && heading.innerText || '').trim(), inputs.join(','), clicks.join('|'), busy].join(' ~ ').slice(0, 1200);
    };
`;

const PAGE_STATE = String.raw`function(passwordDone) {
    ${PAGE_HELPERS}
    const first = (selector) => [...document.querySelectorAll(selector)].find(visible) || null;
    const usable = (el) => {
        if (!visible(el)) return false;
        const rect = el.getBoundingClientRect();
        return rect.width >= 80 && rect.height >= 24;
    };
    const firstUsable = (selector) => [...document.querySelectorAll(selector)].find(usable) || null;
    const all = everything();
    const sig = signature();
    const choices = all.filter((el) => el.matches && el.matches(CLICKABLE));
    const headingText = (first('h1, #loginHeader, [role="heading"]') || {}).innerText || '';
    const text = ((document.body && document.body.innerText || '') + ' ' + choices.filter(shown).map(label).join(' ')).replace(/[ \t\r\n]+/g, ' ');
    if (/account (is|has been) (temporarily )?locked|locked out|account is blocked|sign-?in (was|is) blocked|tried to sign in too many times/i.test(text + ' ' + headingText)) return { state: 'locked', sig, detail: headingText.trim().slice(0, 120) };
    const otpBox = [...document.querySelectorAll('input[name="otc"], input[autocomplete="one-time-code"], #idTxtBx_SAOTCC_OTC')].find((el) => usable(el) && /^(text|tel|number|password)?$/i.test(el.type || 'text'));
    if (otpBox) return { state: 'otp', sig };
    if (firstUsable('input[name="passwd"], input[type="password"]')) return { state: 'password', sig };
    if (firstUsable('input[name="loginfmt"], input[type="email"]')) return { state: 'login', sig };
    const codeChoice = all.some((el) => shown(el) && isCode(el));
    const passwordChoice = all.some((el) => shown(el) && isPassword(el));
    if (passwordChoice && !passwordDone) return { state: 'passwordChoice', sig };
    if (codeChoice) return { state: 'proof', sig };
    if (passwordChoice) return { state: 'passwordChoice', sig };
    const stay = [...document.querySelectorAll('h1, #loginHeader, [role="heading"], #KmsiDescription')].find((el) => visible(el) && /stay signed in/i.test(el.innerText || ''));
    if (stay) return { state: 'kmsi', sig };
    if (choices.some((el) => shown(el) && otherName(label(el)))) return { state: 'other', sig };
    if (/\buse my password\b/i.test(text) && !passwordDone) return { state: 'passwordChoice', sig };
    if (/\buse a verification code\b/i.test(text)) return { state: 'proof', sig };
    if (/face, fingerprint|security key|passkey|windows hello/i.test(text + ' ' + headingText)) return { state: 'passkey', sig, detail: headingText.trim().slice(0, 120) };
    const skip = [...document.querySelectorAll('a, button, [role="button"], input[type="button"]')].find((el) => visible(el) && /skip (for now|setup)|ask later|not now/i.test(el.innerText || el.value || ''));
    if (skip || /keep your account secure|more information required/i.test(text + ' ' + headingText)) return { state: 'proofup', sig };
    const tiles = [...document.querySelectorAll('#tilesHolder .tile, [role="listitem"]')].filter(visible);
    if (tiles.length) return { state: 'picker', sig };
    if (/permissions requested|needs permission/i.test(text)) return { state: 'consent', sig };
    const err = first('#passwordError, #usernameError, #idSpan_SAOTCC_Error_OTC, [role="alert"]');
    if (err && (err.innerText || '').trim()) return { state: 'error', sig, detail: err.innerText.trim().slice(0, 180) };
    const heading = first('h1, #loginHeader, [role="heading"]');
    return { state: 'wait', sig, detail: ((heading && heading.innerText) || document.title || '').trim().slice(0, 120) };
}`;

const PAGE_SIGNATURE = String.raw`function() {
    ${PAGE_HELPERS}
    return signature();
}`;

// Returns the element to click for one choice, climbing to the nearest clickable
// ancestor (also across shadow roots) and never returning a passkey, text, or call option.
const CHOICE_FINDER = String.raw`function(kind) {
    ${PAGE_HELPERS}
    const all = everything();
    const matchers = {
        code: isCode,
        password: isPassword,
        other: (el) => el.matches && el.matches(CLICKABLE) && otherName(label(el)),
        submit: (el) => el.matches && el.matches('#idSubmit_SAOTCC_Continue, #idSIButton9, button[type="submit"], input[type="submit"]'),
        skip: (el) => el.matches && el.matches('a, button, [role="button"], input[type="button"]') && /skip (for now|setup)|ask later|not now/i.test(label(el))
    };
    const test = matchers[kind];
    if (!test) return null;
    const area = (el) => { const rect = el.getBoundingClientRect(); return rect.width * rect.height; };
    const safe = (el) => {
        if (!el || badValue(valueOf(el))) return false;
        const own = ownName(el);
        if (passwordName(own) || codeName(own) || otherName(own)) return true;
        return !bad.test(own) && !bad.test(label(el));
    };
    const parentOf = (el) => el.parentElement || (el.getRootNode && el.getRootNode().host) || null;
    const up = (el) => { for (let cur = el; cur; cur = parentOf(cur)) { if (cur.matches && cur.matches(CLICKABLE) && cur !== document.body) return cur; } return null; };
    const down = (el) => [...el.querySelectorAll('button, a, [role="button"], [role="link"], input[type="button"], input[type="submit"]')].find(shown) || null;
    const hits = all.filter((el) => shown(el) && !(el.disabled) && test(el) && safe(el)).sort((a, b) => area(a) - area(b));
    if (kind === 'submit') {
        const order = ['#idSubmit_SAOTCC_Continue', '#idSIButton9', 'button[type="submit"]', 'input[type="submit"]'];
        hits.sort((a, b) => order.findIndex((s) => a.matches(s)) - order.findIndex((s) => b.matches(s)));
    }
    for (const hit of hits) {
        const target = up(hit) || down(hit) || hit;
        if (safe(target)) return target;
        if (safe(hit)) return hit;
    }
    return null;
}`;

// Redacted page snapshot: labels, tags, roles, data-value, shadow/iframe placement,
// boxes and what sits on top of each element's center. No input values.
const PAGE_SNAPSHOT = String.raw`function() {
    const red = (value) => String(value || '').replace(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/gi, '[account]').replace(/\d{5,}/g, '[digits]').replace(/\s+/g, ' ').trim().slice(0, 100);
    const out = { url: location.host + location.pathname, title: red(document.title), viewport: [innerWidth, innerHeight], frames: [], elements: [] };
    const tagOf = (el) => el ? el.tagName.toLowerCase() + (el.id ? '#' + red(el.id) : '') + (el.getAttribute('data-value') ? '[data-value=' + red(el.getAttribute('data-value')) + ']' : '') : 'none';
    const visit = (root, shadow, frame, offsetX, offsetY) => {
        for (const el of root.querySelectorAll('*')) {
            if (out.elements.length >= 220) return;
            if (el.shadowRoot) visit(el.shadowRoot, true, frame, offsetX, offsetY);
            const tag = el.tagName.toLowerCase();
            if (tag === 'iframe') {
                let doc = null;
                try { doc = el.contentDocument; } catch {}
                const r = el.getBoundingClientRect();
                let src = '';
                try { const u = new URL(el.src, location.href); src = u.host + u.pathname; } catch {}
                out.frames.push({ src: red(src), sameOrigin: !!doc, rect: [r.x, r.y, r.width, r.height].map(Math.round) });
                if (doc) { const nested = frame + 1; visit(doc, shadow, nested, offsetX + r.x, offsetY + r.y); }
                continue;
            }
            const role = el.getAttribute('role') || '';
            const dataValue = el.getAttribute('data-value') || '';
            const style = getComputedStyle(el);
            const parentCursor = el.parentElement ? getComputedStyle(el.parentElement).cursor : '';
            const interesting = /^(button|a|input|select|textarea|h1|h2|h3|label|form)$/.test(tag) || role || dataValue || el.hasAttribute('tabindex') || el.hasAttribute('onclick') || (style.cursor === 'pointer' && parentCursor !== 'pointer');
            if (!interesting) continue;
            const r = el.getBoundingClientRect();
            const cx = r.x + r.width / 2;
            const cy = r.y + r.height / 2;
            let hit = '';
            if (r.width > 0 && r.height > 0 && frame === 0) {
                const host = el.getRootNode();
                const top = (host && host.elementFromPoint) ? host.elementFromPoint(cx, cy) : document.elementFromPoint(cx, cy);
                hit = top === el ? 'self' : (top && el.contains(top) ? 'child ' + tagOf(top) : (top && top.contains(el) ? 'ancestor ' + tagOf(top) : 'other ' + tagOf(top)));
            }
            const isInput = tag === 'input' || tag === 'textarea' || tag === 'select';
            const ownText = isInput ? (/^(button|submit)$/i.test(el.type) ? el.value : '') : (el.innerText || el.textContent || '');
            out.elements.push({
                tag,
                type: isInput ? (el.type || '') : (el.getAttribute('type') || ''),
                name: isInput ? red(el.name) : '',
                id: red(el.id),
                role,
                dataValue: red(dataValue),
                label: red(el.getAttribute('aria-label') || ownText || el.getAttribute('title') || ''),
                tabindex: el.getAttribute('tabindex'),
                disabled: !!el.disabled || el.getAttribute('aria-disabled') === 'true',
                onclick: el.hasAttribute('onclick'),
                display: style.display,
                visibility: style.visibility,
                opacity: style.opacity,
                pointerEvents: style.pointerEvents,
                cursor: style.cursor,
                rect: [r.x + offsetX, r.y + offsetY, r.width, r.height].map(Math.round),
                hit,
                shadow,
                frame
            });
        }
    };
    visit(document, false, 0, 0, 0);
    return out;
}`;

async function evaluate(client, sessionId, expression) {
    const result = await client.send('Runtime.evaluate', {
        expression,
        returnByValue: true,
        awaitPromise: true
    }, sessionId);
    if (result.exceptionDetails) {
        const error = new Error('The Microsoft sign-in page could not be read.');
        const details = result.exceptionDetails;
        error.detail = redact(String((details.exception && details.exception.description) || details.text || '').split('\n')[0]);
        throw error;
    }
    return result.result ? result.result.value : null;
}

async function act(client, sessionId, selectorSource, value) {
    const found = await client.send('Runtime.evaluate', {
        expression: selectorSource,
        returnByValue: false
    }, sessionId);
    const objectId = found.result && found.result.objectId;
    if (!objectId) return false;
    if (value === undefined) {
        let label = '';
        try {
            const named = await client.send('Runtime.callFunctionOn', {
                objectId,
                returnByValue: true,
                functionDeclaration: `function() {
                    const text = (this.innerText || this.textContent || this.value || (this.getAttribute && this.getAttribute('aria-label')) || '').replace(/\\s+/g, ' ').trim();
                    return text.slice(0, 80);
                }`
            }, sessionId);
            label = redact(named.result && named.result.value);
        } catch (error) {
            if (!/context with specified id|Execution context was destroyed|Inspected target navigated/i.test(String(error && error.message))) throw error;
        }
        await client.send('Runtime.callFunctionOn', {
            objectId,
            functionDeclaration: `function() { this.scrollIntoView({ block: 'center', inline: 'center' }); }`
        }, sessionId).catch(() => {});
        await new Promise((resolve) => setTimeout(resolve, 120));
        const box = await client.send('Runtime.callFunctionOn', {
            objectId,
            returnByValue: true,
            functionDeclaration: `function() {
                const rect = this.getBoundingClientRect();
                return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2, w: rect.width, h: rect.height };
            }`
        }, sessionId);
        const point = box.result && box.result.value;
        if (point && point.w >= 2 && point.h >= 2) {
            const x = Math.round(point.x);
            const y = Math.round(point.y);
            try {
                await client.send('Runtime.callFunctionOn', {
                    objectId,
                    functionDeclaration: 'function() { this.focus(); }'
                }, sessionId);
            } catch {}
            const events = [
                { type: 'mouseMoved', x, y, button: 'none', buttons: 0, pointerType: 'mouse' },
                { type: 'mousePressed', x, y, button: 'left', buttons: 1, clickCount: 1, pointerType: 'mouse' },
                { type: 'mouseReleased', x, y, button: 'left', buttons: 0, clickCount: 1, pointerType: 'mouse' }
            ];
            for (const params of events) {
                try {
                    await client.send('Input.dispatchMouseEvent', params, sessionId);
                } catch (error) {
                    if (!/wasn't found|not found/i.test(String(error && error.message))) throw error;
                    break;
                }
                await new Promise((resolve) => setTimeout(resolve, 40));
            }
        }
        try {
            await client.send('Runtime.callFunctionOn', {
                objectId,
                functionDeclaration: 'function() { this.click(); }'
            }, sessionId);
        } catch (error) {
            if (!/context with specified id|Execution context was destroyed|Inspected target navigated/i.test(String(error && error.message))) throw error;
        }
        process.stderr.write(`Keeper sign-in: clicked ${label || 'a sign-in control'}.\n`);
        return label || true;
    }
    await client.send('Runtime.callFunctionOn', {
        objectId,
        functionDeclaration: `function(v) {
            this.focus();
            const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
            if (descriptor && descriptor.set) descriptor.set.call(this, v);
            else this.value = v;
            this.dispatchEvent(new Event('input', { bubbles: true }));
            this.dispatchEvent(new Event('change', { bubbles: true }));
        }`,
        arguments: [{ value }]
    }, sessionId);
    return true;
}

const VISIBLE = `const visible = (el) => { if (!el) return false; const style = getComputedStyle(el); if (style.display === 'none' || style.visibility === 'hidden' || Number(style.opacity) === 0) return false; const rect = el.getBoundingClientRect(); return rect.width >= 40 && rect.height >= 16; };`;

function decodeBase32(secret) {
    const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';
    const clean = String(secret || '').replace(/=+$/g, '').replace(/[\s-]/g, '').toUpperCase();
    let buffer = 0;
    let bits = 0;
    const out = [];
    for (const char of clean) {
        const idx = alphabet.indexOf(char);
        if (idx < 0) return Buffer.alloc(0);
        buffer = (buffer << 5) | idx;
        bits += 5;
        if (bits >= 8) {
            bits -= 8;
            out.push((buffer >> bits) & 0xff);
            buffer &= (1 << bits) - 1 || 0;
        }
    }
    return Buffer.from(out);
}

function parseTotp(raw) {
    let text = String(raw || '').trim();
    if (!text) return null;
    if (!/^otpauth:/i.test(text)) text = `otpauth://totp/?secret=${encodeURIComponent(text)}`;
    let url;
    try { url = new URL(text); } catch { return null; }
    const key = decodeBase32(url.searchParams.get('secret') || '');
    if (!key.length) return null;
    const period = Number(url.searchParams.get('period') || 30);
    const digits = Number(url.searchParams.get('digits') || 6);
    return {
        key,
        period: Number.isFinite(period) && period >= 5 ? Math.floor(period) : 30,
        digits: Number.isFinite(digits) && digits >= 6 && digits <= 8 ? Math.floor(digits) : 6,
        algorithm: url.searchParams.get('algorithm') || 'SHA1'
    };
}

function hotp(key, counter, digits, algorithm) {
    const buf = Buffer.alloc(8);
    buf.writeBigUInt64BE(BigInt(counter));
    const name = String(algorithm || 'SHA1').toLowerCase().replace(/-/g, '');
    const hmac = createHmac(name, key).update(buf).digest();
    const offset = hmac[hmac.length - 1] & 0x0f;
    const bin = ((hmac[offset] & 0x7f) << 24) | (hmac[offset + 1] << 16) | (hmac[offset + 2] << 8) | hmac[offset + 3];
    return String(bin % (10 ** digits)).padStart(digits, '0');
}

async function freshTotp(spec) {
    const period = spec.period;
    const remain = period - (Math.floor(Date.now() / 1000) % period);
    if (remain < 8) {
        process.stderr.write('Keeper sign-in: waiting for a fresh authenticator code.\n');
        await new Promise((resolve) => setTimeout(resolve, (remain + 1) * 1000));
    }
    const counter = Math.floor(Date.now() / 1000 / period);
    return hotp(spec.key, counter, spec.digits, spec.algorithm);
}

async function otpRejected(client, sessionId) {
    const found = await evaluate(client, sessionId, `(() => {
        ${VISIBLE}
        const dedicated = [...document.querySelectorAll('#idSpan_SAOTCC_Error_OTC, [id*="Error_OTC" i]')].find((node) => visible(node) && (node.innerText || '').trim());
        if (dedicated) return { dedicated: true };
        const alert = [...document.querySelectorAll('[role="alert"]')].find((node) => visible(node) && (node.innerText || '').trim());
        return { dedicated: false, alert: alert ? alert.innerText.trim().slice(0, 180) : '' };
    })()`);
    if (!found) return false;
    if (found.dedicated) return true;
    return /didn.?t enter the expected|incorrect|invalid|wrong code|didn.?t work|did not work|expired|old code/i.test(String(found.alert || ''));
}

function firstUsable(selectors) {
    const list = JSON.stringify(selectors);
    return `(() => { ${VISIBLE} const selectors = ${list}; for (const selector of selectors) { const found = [...document.querySelectorAll(selector)].find((el) => { if (!visible(el)) return false; const rect = el.getBoundingClientRect(); return rect.width >= 80 && rect.height >= 24; }); if (found) return found; } return null; })()`;
}

async function passwordRejected(client, sessionId) {
    const found = await evaluate(client, sessionId, `(() => {
        ${VISIBLE}
        const dedicated = [...document.querySelectorAll('#passwordError')].find((node) => visible(node) && (node.innerText || '').trim());
        if (dedicated) return { dedicated: true };
        const alert = [...document.querySelectorAll('[role="alert"]')].find((node) => visible(node) && (node.innerText || '').trim());
        return { dedicated: false, alert: alert ? alert.innerText.trim().slice(0, 180) : '' };
    })()`);
    if (!found) return false;
    if (found.dedicated) return true;
    return /password is incorrect|account or password is incorrect|that password is incorrect|wrong password/i.test(String(found.alert || ''));
}

async function pageWaitSummary(client, sessionId) {
    const summary = await evaluate(client, sessionId, `(() => {
        ${VISIBLE}
        const inputs = [...document.querySelectorAll('input')].filter(visible).map((el) => {
            const rect = el.getBoundingClientRect();
            return (el.type || 'text') + (el.name ? ':' + el.name : '') + ' ' + Math.round(rect.width) + 'x' + Math.round(rect.height);
        }).slice(0, 6);
        const buttons = [...document.querySelectorAll('button, a, [role="button"], input[type="submit"]')].filter(visible).map((el) => (el.innerText || el.value || '').trim().replace(/\\s+/g, ' ').slice(0, 40)).filter(Boolean).slice(0, 6);
        const values = [...document.querySelectorAll('[data-value]')].filter(visible).map((el) => el.getAttribute('data-value') || '').filter(Boolean).slice(0, 6);
        return { inputs, buttons, values };
    })()`);
    const inputs = summary && Array.isArray(summary.inputs) ? summary.inputs.join(', ') : '';
    const buttons = summary && Array.isArray(summary.buttons) ? summary.buttons.join(' | ') : '';
    const values = summary && Array.isArray(summary.values) ? summary.values.join(', ') : '';
    return redact(`inputs ${inputs}; buttons ${buttons}; values ${values}`);
}

function firstVisible(selectors) {
    const list = JSON.stringify(selectors);
    return `(() => { ${VISIBLE} const selectors = ${list}; for (const selector of selectors) { const found = [...document.querySelectorAll(selector)].find(visible); if (found) return found; } return null; })()`;
}

const WEBAUTHN_OFF = `Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
const rejectCredential = () => Promise.reject(new DOMException('A passkey is not available for this sign-in.', 'NotSupportedError'));
if (navigator.credentials) {
    navigator.credentials.get = rejectCredential;
    navigator.credentials.create = rejectCredential;
}
if (window.PublicKeyCredential) {
    PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable = () => Promise.resolve(false);
    PublicKeyCredential.isConditionalMediationAvailable = () => Promise.resolve(false);
}`;

// Center of the element after scrolling, plus what is on top of that point,
// so a mouse click never lands on a passkey, text, or call option.
const CLICK_POINT = String.raw`function() {
    this.scrollIntoView({ block: 'center', inline: 'center' });
    const r = this.getBoundingClientRect();
    const x = r.x + r.width / 2;
    const y = r.y + r.height / 2;
    const root = this.getRootNode();
    const hit = (root && root.elementFromPoint) ? root.elementFromPoint(x, y) : document.elementFromPoint(x, y);
    const owns = !!hit && (hit === this || this.contains(hit));
    const hitLabel = hit ? String((hit.getAttribute && hit.getAttribute('aria-label')) || hit.innerText || '') : '';
    const hitValue = hit && hit.getAttribute ? (hit.getAttribute('data-value') || '') : '';
    const hitBad = !!hit && !owns && (/passkey|security key|fingerprint|\bface\b|\btext\b|\bsms\b|\bcall\b|\bpin\b|windows hello/i.test(hitLabel) || /^(FidoKey|OneWaySMS|TwoWayVoice)/i.test(hitValue));
    return { x, y, w: r.width, h: r.height, owns, hitBad, hitTag: hit ? hit.tagName.toLowerCase() : 'none' };
}`;

const SNAPSHOT_KEEP = 20;

function snapshotFolder(input) {
    return input.snapshotDir || process.env.EOA_MS_LOGIN_SNAPSHOT_DIR || join(tmpdir(), 'eoa-ms-login-snapshots');
}

async function pruneSnapshots(dir) {
    try {
        const names = (await readdir(dir)).filter((name) => /^eoa-ms-login-snapshot-\d+-[\w-]+\.json$/.test(name)).sort();
        for (const name of names.slice(0, Math.max(0, names.length - SNAPSHOT_KEEP))) await rm(join(dir, name), { force: true });
    } catch {}
}

async function run(input) {
    const pidFile = `${input.tokenFile}.pid`;
    const launched = await launchBrowser(pidFile);
    let client;
    let inputSocket = null;
    let totpSpec = null;
    const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
    try {
        const version = await fetch(`http://127.0.0.1:${launched.port}/json/version`).then((response) => response.json());
        client = connect(version.webSocketDebuggerUrl);
        await client.ready;
        let authCode = '';
        let authError = '';
        const redirectUri = input.redirectUri || 'http://localhost';
        const takeUrl = (url) => {
            try {
                if (!url || url.indexOf(redirectUri) !== 0) return;
                const parsed = new URL(url);
                const code = parsed.searchParams.get('code');
                if (code) authCode = code;
                const failure = parsed.searchParams.get('error_description') || parsed.searchParams.get('error');
                if (failure && !code) authError = redact(failure);
            } catch {}
        };
        client.on((message) => {
            if (message.method === 'Page.frameNavigated') takeUrl(message.params.frame && message.params.frame.url);
            if (message.method === 'Network.requestWillBeSent') takeUrl(message.params.request && message.params.request.url);
        });
        const created = await client.send('Target.createTarget', { url: 'about:blank' });
        let sessionId = '';
        let pageTargetId = '';
        let lastAction = 'opening the sign-in page';
        let lastState = '';
        const lostContext = (error) => /context with specified id|Execution context was destroyed|Inspected target navigated|Session with given id not found|Target closed|No session with given id|Cannot find context/i.test(String(error && error.message));
        const attachPage = async (targetId) => {
            const attached = await client.send('Target.attachToTarget', { targetId, flatten: true });
            sessionId = attached.sessionId;
            pageTargetId = targetId;
            try { await client.send('Target.activateTarget', { targetId }); } catch {}
            await client.send('Page.enable', {}, sessionId);
            await client.send('Runtime.enable', {}, sessionId);
            await client.send('Network.enable', {}, sessionId);
            await client.send('Page.addScriptToEvaluateOnNewDocument', { source: WEBAUTHN_OFF }, sessionId);
            try { await client.send('Emulation.setFocusEmulationEnabled', { enabled: true }, sessionId); } catch {}
            try { await client.send('Page.bringToFront', {}, sessionId); } catch {}
        };
        const refreshPage = async () => {
            const list = await fetch(`http://127.0.0.1:${launched.port}/json/list`).then((response) => response.json()).catch(() => []);
            const pages = (Array.isArray(list) ? list : []).filter((item) => item && item.type === 'page');
            const pick = pages.find((item) => /login\.microsoftonline\.com|login\.microsoft\.com|login\.live\.com/i.test(item.url || ''))
                || pages.find((item) => item.id === pageTargetId)
                || pages.find((item) => item.url && item.url !== 'about:blank' && !String(item.url).startsWith('devtools:'));
            if (!pick) throw new Error(lastAction ? `The sign-in page closed after the ${lastAction}.` : 'The sign-in page closed.');
            if (pick.id === pageTargetId) {
                try {
                    await client.send('Runtime.evaluate', { expression: '1', returnByValue: true }, sessionId);
                    return;
                } catch (error) {
                    if (!lostContext(error)) throw error;
                }
            }
            await attachPage(pick.id);
        };
        await attachPage(created.targetId);

        const snapDir = snapshotFolder(input);
        const snapshots = [];
        const clicks = { password: 0, code: 0, other: 0 };
        const tries = { password: 0, code: 0, other: 0, submit: 0 };
        let readError = '';
        const saveSnapshot = async (reason, extra) => {
            if (snapshots.length >= 6) return;
            let page = null;
            try { page = await evaluate(client, sessionId, `(${PAGE_SNAPSHOT})()`); } catch (error) { page = { error: redact(error.detail || error.message) }; }
            const frames = [];
            try {
                const tree = await client.send('Page.getFrameTree', {}, sessionId);
                const visit = (node, depth) => {
                    if (!node || !node.frame) return;
                    let where = '';
                    try { const parsed = new URL(node.frame.url); where = parsed.host + parsed.pathname; } catch { where = String(node.frame.url || '').slice(0, 40); }
                    frames.push({ depth, url: redact(where) });
                    for (const child of node.childFrames || []) visit(child, depth + 1);
                };
                visit(tree.frameTree, 0);
            } catch {}
            const doc = { at: new Date().toISOString(), reason, state: lastState, clicks, tries, readError, extra: extra || null, frames, page };
            try {
                await mkdir(snapDir, { recursive: true });
                const file = join(snapDir, `eoa-ms-login-snapshot-${Date.now()}-${String(reason).replace(/[^\w-]+/g, '-').slice(0, 40)}.json`);
                await writeFile(file, JSON.stringify(doc, null, 1), 'utf8');
                snapshots.push(file);
                process.stderr.write(`Keeper sign-in: saved page snapshot ${file}\n`);
                await pruneSnapshots(snapDir);
            } catch {}
        };
        const sendInput = async (method, params) => {
            try {
                return await client.send(method, params, sessionId);
            } catch (error) {
                if (!/wasn't found|not found/i.test(String(error && error.message))) throw error;
            }
            if (!inputSocket) {
                const list = await fetch(`http://127.0.0.1:${launched.port}/json/list`).then((response) => response.json()).catch(() => []);
                const pages = Array.isArray(list) ? list : [];
                const page = pages.find((item) => item.id === pageTargetId && item.webSocketDebuggerUrl)
                    || pages.find((item) => item.type === 'page' && item.webSocketDebuggerUrl && !String(item.url || '').startsWith('devtools:'));
                if (!page) throw new Error('The hidden browser did not expose the sign-in page.');
                inputSocket = connect(page.webSocketDebuggerUrl);
                await inputSocket.ready;
            }
            return inputSocket.send(method, params);
        };
        const pageSignature = () => evaluate(client, sessionId, `(${PAGE_SIGNATURE})()`);
        const waitForChange = async (before, ms) => {
            const end = Date.now() + ms;
            while (Date.now() < end) {
                await sleep(250);
                if (authCode || authError) return true;
                try {
                    if ((await pageSignature()) !== before) return true;
                } catch (error) {
                    if (lostContext(error) || error.detail !== undefined) return true;
                    throw error;
                }
            }
            return false;
        };
        const findChoice = async (kind) => {
            const found = await client.send('Runtime.evaluate', { expression: `(${CHOICE_FINDER})(${JSON.stringify(kind)})`, returnByValue: false }, sessionId);
            if (found.exceptionDetails) throw new Error('The Microsoft sign-in page could not be read.');
            return (found.result && found.result.objectId) || '';
        };
        const callOn = async (objectId, functionDeclaration) => {
            const result = await client.send('Runtime.callFunctionOn', { objectId, functionDeclaration, returnByValue: true }, sessionId);
            return result.result ? result.result.value : undefined;
        };
        // A click counts only when the page changes. Microsoft's chooser listens for a
        // trusted pointerup, so the center mouse click goes first. element.click() is untrusted.
        const clickChoice = async (kind, waitMs) => {
            let objectId = await findChoice(kind);
            if (!objectId) return { found: false, changed: false, method: '' };
            const before = await pageSignature();
            let label = '';
            try {
                label = redact(await callOn(objectId, `function() {
                    const aria = (this.getAttribute && this.getAttribute('aria-label')) || '';
                    const text = (this.innerText || this.textContent || this.value || aria || '').replace(/\\s+/g, ' ').trim();
                    return text.slice(0, 80);
                }`));
            } catch (error) {
                if (lostContext(error)) return { found: true, changed: true, method: 'click' };
            }
            if (/face, fingerprint|security key|passkey|windows hello/i.test(label)) return { found: false, changed: false, method: '' };
            const point = await callOn(objectId, CLICK_POINT);
            const press = async (useSession) => {
                if (!point || point.w < 2 || point.h < 2 || point.hitBad) return;
                const x = Math.round(point.x);
                const y = Math.round(point.y);
                const target = useSession ? sessionId : undefined;
                for (const params of [
                    { type: 'mouseMoved', x, y, pointerType: 'mouse' },
                    { type: 'mousePressed', x, y, button: 'left', clickCount: 1, pointerType: 'mouse' },
                    { type: 'mouseReleased', x, y, button: 'left', clickCount: 1, pointerType: 'mouse' }
                ]) {
                    await sendInput('Input.dispatchMouseEvent', params);
                    await sleep(40);
                }
            };
            process.stderr.write(`Keeper sign-in: clicked ${label || 'a sign-in control'}.\n`);
            try { await press(true); } catch (error) { if (!lostContext(error)) throw error; }
            if (await waitForChange(before, waitMs)) return { found: true, changed: true, method: 'mouse', point, label };
            try { await press(false); } catch (error) { if (!lostContext(error)) throw error; }
            if (await waitForChange(before, Math.min(waitMs, 1500))) return { found: true, changed: true, method: 'mouse', point, label };
            objectId = await findChoice(kind);
            if (!objectId) return { found: true, changed: true, method: 'mouse', point, label };
            try { await callOn(objectId, 'function() { this.focus(); }'); } catch (error) { if (lostContext(error)) return { found: true, changed: true, method: 'mouse', point, label }; throw error; }
            await sendInput('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, nativeVirtualKeyCode: 13, text: '\r' });
            await sendInput('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, nativeVirtualKeyCode: 13 });
            if (await waitForChange(before, waitMs)) return { found: true, changed: true, method: 'enter', point, label };
            objectId = await findChoice(kind);
            if (!objectId) return { found: true, changed: true, method: 'enter', point, label };
            try {
                await callOn(objectId, 'function() { this.click(); }');
            } catch (error) {
                if (lostContext(error)) return { found: true, changed: true, method: 'click', point, label };
                throw error;
            }
            if (await waitForChange(before, waitMs)) return { found: true, changed: true, method: 'click', point, label };
            return { found: true, changed: false, method: '', point, label };
        };
        const choose = async (kind, maxTries, what) => {
            if (tries[kind] >= maxTries) return false;
            tries[kind] += 1;
            lastAction = `${what} click`;
            process.stderr.write(`Keeper sign-in: choosing ${what}.\n`);
            const result = await clickChoice(kind, 3500);
            if (result.changed) {
                clicks[kind] += 1;
                process.stderr.write(`Keeper sign-in: ${what} opened (${result.method}).\n`);
                await refreshPage();
                return true;
            }
            await saveSnapshot(`${kind}-no-change`, { found: result.found, point: result.point || null });
            return false;
        };
        const submit = async (what) => {
            tries.submit += 1;
            lastAction = `${what} submit`;
            const result = await clickChoice('submit', 8000);
            if (result.changed) {
                await refreshPage();
                return;
            }
            await saveSnapshot(`${what}-submit-no-change`, { found: result.found, point: result.point || null });
        };

        totpSpec = parseTotp(input.totp);
        input.totp = '';
        input.otp = '';
        if (!totpSpec) throw new Error('Keeper has no authenticator code for this sign-in account.');
        process.stderr.write('Keeper sign-in: opening the Microsoft session.\n');
        await client.send('Page.navigate', { url: input.authorize }, sessionId);

        const done = { login: 0, password: 0, otp: 0, kmsi: 0, consent: 0, picker: 0, proofup: 0, passkeySeen: 0 };
        const deadline = Date.now() + 150000;
        let lastDetail = '';
        let repeatKey = '';
        let repeatCount = 0;
        const snapped = new Set();
        while (Date.now() < deadline && !authCode && !authError) {
            let state = null;
            try {
                state = await evaluate(client, sessionId, `(${PAGE_STATE})(${done.password ? 'true' : 'false'})`);
                readError = '';
            } catch (error) {
                if (lostContext(error)) await refreshPage();
                else if (error.detail !== undefined) readError = error.detail;
                await sleep(700);
                continue;
            }
            try {
            const name = state && state.state ? state.state : 'wait';
            lastState = name;
            if (state && state.detail) lastDetail = redact(state.detail);
            const key = `${name}\n${state && state.sig}`;
            if (key === repeatKey) repeatCount += 1;
            else { repeatKey = key; repeatCount = 1; }
            if (repeatCount === 8 && !snapped.has(key)) {
                snapped.add(key);
                await saveSnapshot(`repeat-${name}`);
            }
            if (name !== 'passkey') done.passkeySeen = 0;
            if (name === 'locked') throw new Error(`Microsoft says this account is locked or blocked${lastDetail ? ` (${lastDetail})` : ''}.`);
            if (name === 'error') throw new Error(lastDetail || 'Microsoft rejected the sign-in.');
            if (name === 'password') {
                if (!done.password) {
                    process.stderr.write('Keeper sign-in: sending the password.\n');
                    lastAction = 'password click';
                    const filled = await act(client, sessionId, firstUsable(['input[name="passwd"]', 'input[type="password"]']), input.password);
                    if (!filled) throw new Error('Microsoft did not show the password box.');
                    input.password = '';
                    done.password = Date.now();
                    await submit('password');
                } else {
                    let rejected = false;
                    try { rejected = await passwordRejected(client, sessionId); } catch { rejected = false; }
                    if (rejected) throw new Error('Microsoft rejected the password.');
                }
            } else if (name === 'otp') {
                if (!done.otp) {
                    process.stderr.write('Keeper sign-in: sending the authenticator code.\n');
                    lastAction = 'authenticator-code click';
                    const code = await freshTotp(totpSpec);
                    const filled = await act(client, sessionId, firstUsable(['input[name="otc"]', 'input[autocomplete="one-time-code"]', '#idTxtBx_SAOTCC_OTC']), code);
                    if (!filled) throw new Error('Microsoft did not show the authenticator box.');
                    if (totpSpec && totpSpec.key) totpSpec.key.fill(0);
                    totpSpec = null;
                    done.otp = Date.now();
                    await submit('code');
                } else {
                    let rejected = false;
                    try { rejected = await otpRejected(client, sessionId); } catch { rejected = false; }
                    if (rejected) throw new Error('Microsoft rejected the authenticator code.');
                }
            } else if (name === 'passwordChoice') {
                if (!(await choose('password', 4, '"Use my password"')) && tries.password >= 4) {
                    throw new Error('Microsoft did not open the password page after "Use my password" was clicked 4 times.');
                }
            } else if (name === 'proof') {
                if (!(await choose('code', 4, '"Use a verification code"')) && tries.code >= 4) {
                    throw new Error('Microsoft did not open the code box after "Use a verification code" was clicked 4 times.');
                }
            } else if (name === 'other') {
                if (!(await choose('other', 3, 'more sign-in methods')) && tries.other >= 3) {
                    await saveSnapshot('no-choice');
                    throw new Error('Microsoft asked for a passkey. No password or authenticator-code choice was on the page.');
                }
            } else if (name === 'passkey') {
                const openedPassword = await choose('password', 3, '"Use my password"');
                if (!openedPassword) {
                    const openedCode = await choose('code', 3, '"Use a verification code"');
                    if (!openedCode && tries.password >= 3 && tries.code >= 3) {
                        await saveSnapshot('no-choice');
                        throw new Error('Microsoft asked for a passkey. No password or authenticator-code choice was on the page.');
                    }
                }
            } else if (name === 'login' && !done.login) {
                lastAction = 'email Next click';
                await act(client, sessionId, firstUsable(['input[name="loginfmt"]', 'input[type="email"]']), input.login);
                done.login = Date.now();
                await submit('email');
            } else if (name === 'picker' && !done.picker) {
                await act(client, sessionId, firstVisible(['#tilesHolder .tile', '[role="listitem"]']));
                done.picker = Date.now();
            } else if (name === 'proofup') {
                const labels = await evaluate(client, sessionId, `(() => { ${VISIBLE} return [...document.querySelectorAll('a, button, [role="button"], input[type="button"], input[type="submit"]')].filter(visible).map((el) => (el.innerText || el.value || '').trim()).filter(Boolean).slice(0, 8); })()`);
                const labelText = Array.isArray(labels) ? labels.map(redact).join(' | ') : '';
                if (done.proofup && Date.now() - done.proofup > 8000) throw new Error(`Microsoft is asking to register more security info before this sign-in can finish. ${labelText}`.trim());
                if (!done.proofup) {
                    process.stderr.write('Keeper sign-in: skipping extra security setup.\n');
                    const clicked = await clickChoice('skip', 3500);
                    if (!clicked.found) throw new Error(`Microsoft is asking to register more security info before this sign-in can finish. ${labelText}`.trim());
                    done.proofup = Date.now();
                }
            } else if (name === 'kmsi' && !done.kmsi) {
                await act(client, sessionId, firstVisible(['#idBtn_Back', '#idSIButton9']));
                done.kmsi = Date.now();
            } else if (name === 'consent' && !done.consent) {
                await act(client, sessionId, firstVisible(['#idSIButton9', 'input[type="submit"]', 'button[type="submit"]']));
                done.consent = Date.now();
            }
            } catch (error) {
                if (!lostContext(error)) {
                    if (/locked|rejected the password|No password or authenticator-code choice/i.test(String(error && error.message)) && !snapshots.length) await saveSnapshot('stop');
                    throw error;
                }
                await refreshPage();
            }
            await sleep(700);
        }
        input.password = '';
        input.otp = '';
        input.totp = '';
        if (authError) throw new Error(authError);
        if (!authCode) {
            await saveSnapshot(`final-${lastState || 'unknown'}`);
            let summary = '';
            try { summary = await pageWaitSummary(client, sessionId); } catch { summary = ''; }
            const counts = `clicks password=${clicks.password}/${tries.password} code=${clicks.code}/${tries.code} other=${clicks.other}/${tries.other} submits=${tries.submit}`;
            const detail = [lastDetail, summary, counts, readError ? `read-error ${readError}` : '', snapshots.length ? `snapshots=${snapshots.length}` : ''].filter(Boolean).join(' ');
            throw new Error(detail ? `Microsoft did not finish the sign-in (${detail}).` : 'Microsoft did not finish the sign-in.');
        }
        const body = new URLSearchParams({
            client_id: input.clientId || CLIENT_ID,
            grant_type: 'authorization_code',
            code: authCode,
            redirect_uri: input.redirectUri || 'http://localhost',
            scope: input.scope
        });
        authCode = '';
        const response = await fetch(input.tokenUrl, {
            method: 'POST',
            headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
            body
        });
        const document = await response.json();
        if (!document.access_token) throw new Error(redact(document.error_description || document.error || 'Microsoft did not finish the sign-in.'));
        await writeFile(input.tokenFile, document.access_token, 'utf8');
        document.access_token = '';
        process.stdout.write('ok\n');
    } finally {
        if (totpSpec && totpSpec.key) totpSpec.key.fill(0);
        input.password = '';
        input.otp = '';
        input.totp = '';
        if (inputSocket) inputSocket.close();
        if (client) client.close();
        if (launched.child && !launched.child.killed) launched.child.kill();
        await new Promise((resolve) => setTimeout(resolve, 400));
        await rm(launched.profile, { recursive: true, force: true }).catch(() => {});
    }
}

const raw = await readStdin();
let input;
try {
    input = JSON.parse(raw);
} catch {
    process.stdout.write('error: Sign-in request could not be read.\n');
    process.exit(1);
}
if (!input || !input.authorize || !input.password || !input.totp || !input.tokenFile || !input.tokenUrl || !input.scope) {
    process.stdout.write('error: Keeper has no authenticator code for this sign-in account.\n');
    process.exit(1);
}
try {
    await run(input);
} catch (error) {
    input.password = '';
    input.otp = '';
    input.totp = '';
    process.stdout.write(`error: ${redact(error.message || 'Microsoft did not finish the sign-in.')}\n`);
    process.exit(1);
}
