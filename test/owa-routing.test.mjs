import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdtempSync, rmSync, existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  EmailService,
  EmailSettingsBackend,
  OwaSessionExpiredError,
  apply,
  owaSessionStatus,
  readOwaSession,
  resolveEmailSettings,
  validateSettingsValue,
  writeOwaSession,
} from '../lib/index.js'

const COOKIE_SECRET = 'SyntheticCookieSecretValue0123456789'
const CANARY_SECRET = 'SyntheticCanarySecretValue9876543210'
const CURL = `curl 'https://outlook.office.com/owa/service.svc?action=FindItem&app=Mail' \\
  -X POST \\
  -H 'action: FindItem' \\
  -H 'content-type: application/json; charset=utf-8' \\
  -H 'x-owa-canary: ${CANARY_SECRET}' \\
  -H 'x-anchormailbox: student@univ.example' \\
  -b 'X-OWA-CANARY=${CANARY_SECRET}; OpenIdConnect.token.v1=${COOKIE_SECRET}' \\
  --data-raw '{}'`

/** Isolate the session store under a throwaway DSH_HOME. */
function isolatedHome(t) {
  const previous = process.env.DSH_HOME
  const home = mkdtempSync(join(tmpdir(), 'owa-routing-'))
  process.env.DSH_HOME = home
  t.after(() => {
    if (previous === undefined) delete process.env.DSH_HOME
    else process.env.DSH_HOME = previous
    rmSync(home, { recursive: true, force: true })
  })
  return home
}

const ACCOUNTS_YAML = 'school:\n  provider: owa\n  user: student@univ.example\nwork:\n  provider: qq\n  user: a@qq.com\n  password: synthetic-qq-password\ndefaultAccount: work\n'

function backend(t, findFolders = async () => [{ id: 'inbox-id', name: 'Inbox', distinguishedId: 'inbox' }]) {
  isolatedHome(t)
  const raw = { accountsYaml: ACCOUNTS_YAML }
  const ctx = { settings: { writable: true, describe: () => [], update: async () => {} }, effect() {}, logger: { warn() {} } }
  const instance = new EmailSettingsBackend(ctx, { get: () => raw, config: raw }, raw)
  instance.owaClient = { findFolders }
  return instance
}

const SESSION = {
  url: 'https://outlook.office.com/owa/service.svc?action=FindItem', host: 'outlook.office.com', path: '/owa/service.svc',
  headers: { cookie: 'a=b' }, capturedAt: '2026-12-01T10:00:00.000Z',
}

test('provider owa resolves without IMAP/SMTP hosts, passwords or OAuth', () => {
  const settings = resolveEmailSettings({ accounts: { school: { provider: 'owa', user: 'student@univ.example' } } })
  const cfg = settings.accounts.get('school')
  assert.equal(cfg.transport, 'owa')
  assert.equal(cfg.authKind, 'password')
  assert.equal(cfg.password, '')
  assert.equal(cfg.imap.host, '')
  assert.equal(cfg.oauthProvider, undefined)
  assert.equal(cfg.inboxFolder, 'INBOX')
  assert.throws(() => resolveEmailSettings({ accounts: { school: { provider: 'owa', user: 'not-an-address' } } }), /有效邮箱地址/)
  assert.throws(() => resolveEmailSettings({ accounts: { school: { provider: 'owa', user: 'a@b.fr', saveSent: true } } }), /saveSent/)
  // A stale password from a previous provider never travels into the account.
  assert.equal(resolveEmailSettings({ accounts: { s: { provider: 'owa', user: 'a@b.fr', password: 'old' } } }).accounts.get('s').password, '')
  assert.doesNotThrow(() => validateSettingsValue({ provider: 'owa' }))
})

test('EmailService routes owa accounts to the Outlook web client and others elsewhere', async t => {
  const settings = resolveEmailSettings({ defaultAccount: 'work', accounts: {
    school: { provider: 'owa', user: 'student@univ.example' },
    work: { provider: 'qq', user: 'a@qq.com', password: 'synthetic' },
  } })
  const seen = []
  const client = {
    findFolders: async () => { seen.push('findFolders'); return [{ id: 'inbox-id', name: 'Inbox', distinguishedId: 'inbox' }] },
    findItems: async () => { seen.push('findItems'); return { items: [], offset: 0, more: false } },
  }
  const svc = new EmailService(settings, { owa: { client, session: name => name === 'school' ? SESSION : undefined } })
  t.after(() => svc.dispose())
  let imapUsed = false
  svc.withImap = async () => { imapUsed = true; throw new Error('IMAP must not be dialled for owa') }
  const listed = await svc.list('school', '', 10, 0, false)
  assert.equal(listed.account, 'school')
  assert.deepEqual(seen, ['findFolders', 'findItems'])
  assert.equal(imapUsed, false)
  // The IMAP account still goes to IMAP.
  await assert.rejects(svc.list('work', 'INBOX', 10, 0, false), /IMAP must not be dialled/)
  assert.equal(imapUsed, true)
  // Watch uses the Outlook web cursor, never IMAP UIDs.
  const watch = await svc.watchApi('school', '', 5, 'tool')
  assert.equal(watch.firstRun, true)
})

test('owaConnect stores the session, never echoes secrets, and the card reports it', async t => {
  const instance = backend(t)
  const bad = await instance.owaConnect('school', `curl 'https://evil.example/owa/service.svc' -b 'c=${COOKIE_SECRET}'`)
  assert.equal(bad.ok, false)
  assert.doesNotMatch(bad.message, new RegExp(COOKIE_SECRET))
  assert.match(bad.message, /cURL/)
  const missing = await instance.owaConnect('school', `curl 'https://outlook.office.com/owa/service.svc?action=FindItem' -H 'x-owa-canary: ${CANARY_SECRET}'`)
  assert.equal(missing.ok, false)
  assert.doesNotMatch(missing.message, new RegExp(CANARY_SECRET))

  let card = (await instance.snapshot()).accountsDetail.list.find(c => c.name === 'school')
  assert.equal(card.provider, 'owa')
  assert.equal(card.owaConnected, false)
  assert.match(card.owaHint, /复制为 cURL/)

  const ok = await instance.owaConnect('school', CURL)
  assert.equal(ok.ok, true)
  assert.equal(ok.connected, true)
  assert.match(ok.capturedAt, /^\d{4}-\d\d-\d\dT/)
  assert.equal(ok.warning, undefined)
  assert.doesNotMatch(JSON.stringify(ok), new RegExp(COOKIE_SECRET + '|' + CANARY_SECRET))
  assert.match(readOwaSession('school').headers.cookie, new RegExp(COOKIE_SECRET))

  card = (await instance.snapshot()).accountsDetail.list.find(c => c.name === 'school')
  assert.equal(card.owaConnected, true)
  assert.equal(card.owaCapturedAt, ok.capturedAt)
  assert.equal(card.owaHint, undefined)
  assert.equal(card.authKind, 'password')
  assert.doesNotMatch(JSON.stringify(card), new RegExp(COOKIE_SECRET))

  // The connection test lists folders instead of dialling IMAP/SMTP.
  const tested = await instance.test({ accountsYaml: ACCOUNTS_YAML }, 'school')
  assert.equal(tested.ok, true)
  assert.equal(tested.folders, 1)

  const off = await instance.owaDisconnect('school')
  assert.deepEqual(off, { ok: true, connected: false })
  assert.equal(owaSessionStatus('school').exists, false)
  await assert.rejects(instance.test({ accountsYaml: ACCOUNTS_YAML }, 'school'), /尚未连接/)
})

test('owaConnect refuses a session the server already rejects, and non-owa accounts', async t => {
  const instance = backend(t, async () => { throw new OwaSessionExpiredError('HTTP 440') })
  const expired = await instance.owaConnect('school', CURL)
  assert.equal(expired.ok, false)
  assert.match(expired.message, /会话已失效/)
  assert.equal(readOwaSession('school'), undefined)
  const wrong = await instance.owaConnect('work', CURL)
  assert.equal(wrong.ok, false)
  assert.match(wrong.message, /不是 Outlook 网页通道/)
})

test('a network failure during connect still stores the session with a warning', async t => {
  const instance = backend(t, async () => { throw new Error('ECONNRESET') })
  const result = await instance.owaConnect('school', CURL)
  assert.equal(result.ok, true)
  assert.match(result.warning, /ECONNRESET/)
  assert.ok(readOwaSession('school'))
})

test('owaConnect/owaDisconnect are reachable as settings actions with flat answers', async t => {
  const instance = backend(t)
  const post = body => instance.fetch(new Request('http://127.0.0.1:3080/api/dsh-email/settings', {
    method: 'POST', headers: { 'content-type': 'application/json', 'x-dsh-email-settings': '1', 'sec-fetch-site': 'same-origin' }, body: JSON.stringify(body),
  }))
  const connected = await (await post({ action: 'owaConnect', account: 'school', curl: CURL })).json()
  assert.equal(connected.ok, true)
  assert.equal(connected.connected, true)
  assert.equal(typeof connected.capturedAt, 'string')
  const off = await (await post({ action: 'owaDisconnect', account: 'school' })).json()
  assert.deepEqual(off, { ok: true, connected: false })
})

test('email_health reports the Outlook web session state', async t => {
  isolatedHome(t)
  const defs = []
  const ctx = {
    approval: { request: async () => 'allowed-once' }, get() { return undefined },
    tools: { register(def) { defs.push(def) } }, on() {}, effect() {}, inject() {}, logger: { warn() {} },
    settings: { register() { return { get: () => ({}), replace: async () => {} } }, writable: true },
  }
  apply(ctx, { accounts: { school: { provider: 'owa', user: 'student@univ.example' } } })
  const health = defs.find(d => d.name === 'email_health')
  let value = await health.execute({})
  assert.equal(value.ok, true)
  assert.match(value.checks[0].detail, /^Outlook 网页 \/ student@univ\.example \/ 尚未连接/)
  writeOwaSession('school', SESSION)
  value = await health.execute({})
  assert.match(value.checks[0].detail, /会话已连接于 2026-12-01T10:00:00\.000Z/)
  assert.ok(!existsSync(join(process.env.DSH_HOME, 'never')))
})
