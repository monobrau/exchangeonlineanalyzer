// Checks the threat hunter's alert address extraction (defanged addresses, "User Account:" labels).
// Run: node tests/HunterAlertAddresses.test.js
const fs = require('fs');
const path = require('path');
const src = fs.readFileSync(path.join(__dirname, '..', 'web-runner', 'www', 'hunter.js'), 'utf8');

function grab(name) {
  const start = src.indexOf(`function ${name}(`);
  if (start < 0) throw new Error(`missing ${name}`);
  let i = src.indexOf('{', start);
  let depth = 0;
  for (; i < src.length; i++) {
    if (src[i] === '{') depth++;
    else if (src[i] === '}') {
      depth--;
      if (depth === 0) break;
    }
  }
  return src.slice(start, i + 1);
}

const code = ['isSocEmail', 'refangText', 'emailsIn', 'mailboxesInAlert'].map(grab).join('\n');
const api = new Function(`${code}\nreturn { refangText, emailsIn, mailboxesInAlert };`)();

let fails = 0;
function eq(name, got, want) {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  if (!ok) fails++;
  console.log(`${ok ? 'PASS' : 'FAIL'} ${name}${ok ? '' : `: got ${JSON.stringify(got)} want ${JSON.stringify(want)}`}`);
}

eq('bracket defang', api.emailsIn('User Account: "rod[@]contoso[.]com"'), ['rod@contoso.com']);
eq('paren and brace defang', api.emailsIn('rod(at)contoso(dot)com and ann[@]contoso{dot}com'), ['rod@contoso.com', 'ann@contoso.com']);
eq('spaced defang', api.emailsIn('bob [at] contoso [dot] com'), ['bob@contoso.com']);
eq('dedupe mixed forms', api.emailsIn('rod@contoso.com wrote; rod[@]contoso[.]com again; ROD[@]CONTOSO[.]COM'), ['rod@contoso.com']);
eq('soc sender filtered', api.emailsIn('contact incidents[@]huntress[.]io or rod[@]contoso[.]com'), ['rod@contoso.com']);
eq('plain unchanged', api.emailsIn('Rotate the credentials for rod@contoso.com.'), ['rod@contoso.com']);
eq('label "User Account" with defanged quoted address', api.mailboxesInAlert('User Account:\n- User Account: "rod[@]contoso[.]com"\n- IP Address: "1[.]2[.]3[.]4"'), ['rod@contoso.com']);
eq('label Identity plain', api.mailboxesInAlert('Identity: ann@contoso.com'), ['ann@contoso.com']);
eq('label User principal name', api.mailboxesInAlert('**User Principal Name:** bob[@]contoso[.]com'), ['bob@contoso.com']);

process.exitCode = fails ? 1 : 0;