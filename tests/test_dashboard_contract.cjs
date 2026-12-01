const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const root = process.argv[2] || path.resolve(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'dashboard.html'), 'utf8');
const names = ['usd', 'signedUsd', 'num', 'validateDashboardPayload'];
const context = {};
vm.createContext(context);
for (const name of names) {
  const match = html.match(new RegExp(`    function ${name}\\([^]*?\\n    }`));
  assert.ok(match, `Missing ${name}`);
  vm.runInContext(match[0], context);
}
for (const name of ['usd', 'signedUsd', 'num']) {
  for (const value of [null, undefined, '', NaN, Infinity, -Infinity]) assert.equal(context[name](value), '-');
}
assert.equal(context.usd(0), '$0');
assert.equal(context.signedUsd(0), '$0');
assert.equal(context.num(0), '0');
assert.equal(context.signedUsd(-100), '-$100');
const zero = {qty20:0,qty40:0,teu:0,expected:0,actual:0,gap:0};
const payload = row => ({rows:[row],meta:{targetRows:1,sourceModifiedAt:'2026-10-20T09:44:54+09:00'}});
context.validateDashboardPayload(payload(zero));
context.validateDashboardPayload({rows:[],meta:{targetRows:0,sourceModifiedAt:'2026-10-20T09:44:54+09:00'}});
for (const field of Object.keys(zero)) {
  for (const value of [null, undefined, '', NaN, Infinity]) {
    assert.throws(() => context.validateDashboardPayload(payload({...zero,[field]:value})), /missing or not numeric/);
  }
}
assert.throws(() => context.validateDashboardPayload({rows:[],meta:{targetRows:1}}), /row count/);
assert.throws(() => context.validateDashboardPayload({rows:[zero],meta:{targetRows:1}}), /source timestamp/);
assert.throws(() => context.validateDashboardPayload(payload({...zero,actual:10,gap:0})), /does not reconcile/);
assert.throws(() => context.validateDashboardPayload({meta:{targetRows:0}}), /rows and metadata/);
const liveFile = process.argv[3];
if (liveFile) {
  const live = JSON.parse(fs.readFileSync(liveFile, 'utf8'));
  context.validateDashboardPayload(live);
  console.log(`PASS: missing versus zero, malformed payloads, row count, timestamp, gap reconciliation; ${live.rows.length} actual published rows accepted`);
} else console.log('PASS: missing versus zero, malformed payloads, row count, timestamp and gap reconciliation');

async function checkGoogleRecovery() {
  const account = 'employee@ekmtc.com';
  const storage = new Map();
  const location = {
    origin: 'https://jkpark-create.github.io',
    pathname: '/EFC_LSS_monitoring/',
    protocol: 'https:',
    search: '',
    hash: '',
  };
  let response;
  let appOpens = 0;
  let error;
  const auth = vm.createContext({
    location,
    URLSearchParams,
    crypto: {randomUUID: () => 'test-request-id'},
    sessionStorage: {
      getItem: key => storage.get(key) ?? null,
      setItem: (key, value) => storage.set(key, value),
      removeItem: key => storage.delete(key),
    },
    history: {replaceState: () => { location.hash = ''; }},
    fetch: async () => {
      if (response instanceof Error) throw response;
      return response;
    },
    showApp: () => { appOpens += 1; },
    setLoginError: value => { error = value; },
    t: () => ({
      sessionExpired: 'expired',
      sessionCheckFailed: 'temporary',
      loginCanceled: 'incomplete',
      accountMismatch: 'wrong account',
      domainDenied: () => 'domain denied',
    }),
  });
  vm.runInContext(html.slice(html.indexOf('    const GOOGLE_CLIENT_ID'), html.indexOf('    let appInitialized')), auth);
  vm.runInContext(html.slice(html.indexOf('    function authRedirectUri'), html.indexOf('    function validateDashboardPayload')), auth);

  auth.doLogin();
  const firstLogin = new URL(location.href);
  assert.equal(firstLogin.searchParams.get('prompt'), 'select_account');
  assert.equal(firstLogin.searchParams.get('redirect_uri'), location.origin + location.pathname);
  location.hash = '#access_token=fixture&state=wrong-state';
  await auth.checkSession();
  assert.equal(error, 'incomplete');
  assert.equal(appOpens, 0);

  storage.set('efcLssGoogleToken', 'old-fixture');
  storage.set('efcLssGoogleUser', JSON.stringify({email: account}));
  response = new Error('temporary connection failure');
  await auth.checkSession();
  assert.equal(error, 'temporary');
  assert.equal(storage.get('efcLssGoogleToken'), 'old-fixture');
  response = {status: 401};
  await auth.checkSession();
  assert.equal(error, 'expired');
  assert.equal(storage.has('efcLssGoogleToken'), false);

  const complete = async (email, verified = true) => {
    auth.doLogin();
    const request = new URL(location.href);
    assert.equal(request.searchParams.get('login_hint'), account);
    assert.equal(request.searchParams.has('prompt'), false);
    location.hash = '#access_token=new-fixture&state=' + request.searchParams.get('state');
    response = {ok: true, json: async () => ({email, verified_email: verified})};
    await auth.checkSession();
  };
  await complete(account, false);
  assert.equal(error, 'domain denied');
  await complete('different@ekmtc.com');
  assert.equal(error, 'wrong account');
  assert.equal(appOpens, 0);
  await complete(account);
  assert.equal(appOpens, 1);
  assert.equal(location.hash, '');
  assert.equal(storage.get('efcLssGoogleToken'), 'new-fixture');
  await auth.checkSession();
  assert.equal(appOpens, 2);
  console.log('PASS: Google sign-in and same-account recovery, invalid callback, network failure, and verified account');
}

checkGoogleRecovery().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
