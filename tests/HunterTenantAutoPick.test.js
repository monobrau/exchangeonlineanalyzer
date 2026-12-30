// Checks the threat hunter's tenant auto-pick by mailbox domain.
// Run: node tests/HunterTenantAutoPick.test.js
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

const code = ['asArray', 'refangText', 'addressDomain', 'cleanDomainList', 'domainsFromAuthResponse', 'pickTenantByDomain'].map(grab).join('\n');
const api = new Function(`${code}\nreturn { addressDomain, cleanDomainList, domainsFromAuthResponse, pickTenantByDomain };`)();

let fails = 0;
function eq(name, got, want) {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  if (!ok) fails++;
  console.log(`${ok ? 'PASS' : 'FAIL'} ${name}${ok ? '' : `: got ${JSON.stringify(got)} want ${JSON.stringify(want)}`}`);
}

const tenants = [
  { id: '1', domains: ['contoso.com', 'contoso.onmicrosoft.com', 'contoso-alias.com'] },
  { id: '2', domains: ['fabrikam.com', 'fabrikam.onmicrosoft.com'] },
];

eq('domain of plain address', api.addressDomain('Rod@Contoso.com'), 'contoso.com');
eq('domain of defanged address', api.addressDomain('rod[@]contoso[.]com'), 'contoso.com');
eq('no domain without @', api.addressDomain('rod'), '');
eq('graph auth response domains', api.domainsFromAuthResponse('GRAPH_AUTH_SUCCESS:Contoso|TENANT_ID:00000000-0000-0000-0000-000000000000|DOMAINS:contoso.com,Contoso.onmicrosoft.com'), ['contoso.com', 'contoso.onmicrosoft.com']);
eq('no domains in exchange response', api.domainsFromAuthResponse('EXCHANGE_AUTH_SUCCESS|TENANT_ID:x|ORG:Contoso'), []);
eq('clean list drops junk and dupes', api.cleanDomainList(['A.com', 'a.com', '', 'nodot', '*.b.org']), ['a.com', 'b.org']);
eq('primary domain picks one tenant', api.pickTenantByDomain(['rod@contoso.com'], tenants), { result: 'one', id: '1', domain: 'contoso.com', address: 'rod@contoso.com' });
eq('alias domain picks the tenant', api.pickTenantByDomain(['ann@contoso-alias.com'], tenants), { result: 'one', id: '1', domain: 'contoso-alias.com', address: 'ann@contoso-alias.com' });
eq('onmicrosoft domain picks the tenant', api.pickTenantByDomain(['admin@fabrikam.onmicrosoft.com'], tenants), { result: 'one', id: '2', domain: 'fabrikam.onmicrosoft.com', address: 'admin@fabrikam.onmicrosoft.com' });
eq('subdomain falls back to parent domain', api.pickTenantByDomain(['bob@mail.fabrikam.com'], tenants), { result: 'one', id: '2', domain: 'mail.fabrikam.com', address: 'bob@mail.fabrikam.com' });
eq('defanged alert address matches', api.pickTenantByDomain(['rod[@]contoso[.]com'], tenants), { result: 'one', id: '1', domain: 'contoso.com', address: 'rod@contoso.com' });
eq('unknown domain matches none', api.pickTenantByDomain(['x@example.org'], tenants), { result: 'none', domains: ['example.org'] });
eq('first matching address decides', api.pickTenantByDomain(['x@example.org', 'y@fabrikam.com'], tenants), { result: 'one', id: '2', domain: 'fabrikam.com', address: 'y@fabrikam.com' });
eq('shared domain is ambiguous', api.pickTenantByDomain(['rod@contoso.com'], [...tenants, { id: '3', domains: ['contoso.com'] }]), { result: 'many', ids: ['1', '3'], domain: 'contoso.com', address: 'rod@contoso.com' });
eq('tenant with no domains never matches', api.pickTenantByDomain(['rod@contoso.com'], [{ id: '9', domains: [] }]), { result: 'none', domains: ['contoso.com'] });

process.exitCode = fails ? 1 : 0;
