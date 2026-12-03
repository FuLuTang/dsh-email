import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import {
  OwaSessionError, deleteOwaSession, isAllowedOwaHost, markOwaSessionExpired, owaSessionDir, owaSessionFile, owaSessionFileName,
  owaSessionStatus, parseOwaCurl, readOwaSession, resolveOwaActionUrl, writeOwaSession,
} from '../lib/owa-session.js'

const root = resolve(fileURLToPath(new URL('../', import.meta.url)))
const parent = join(root, 'test', '.owa-session')
mkdirSync(parent, { recursive: true })
const home = mkdtempSync(join(parent, 'isolated-'))
test.after(() => { assert.equal(dirname(home), parent); rmSync(parent, { recursive: true, force: true }) })
const windows = process.platform === 'win32'
const COOKIE = 'X-OWA-CANARY=CANARY-SYNTH; SECRET-SESSION=COOKIE-SYNTHETIC-123'
const fixedNow = () => new Date('2026-12-01T10:00:00Z')

const chromeBash = `curl 'https://outlook.office.com/owa/service.svc?action=FindItem&app=Mail&n=12' \\
  -H 'accept: */*' \\
  -H 'action: FindItem' \\
  -H 'content-type: application/json; charset=utf-8' \\
  -b '${COOKIE}' \\
  -H 'x-owa-canary: CANARY-HEADER' \\
  -H 'X-AnchorMailbox: PUID:1003@tenant.example' \\
  -H 'authorization: Bearer TOKEN-SYNTHETIC' \\
  -H 'user-agent: Mozilla/5.0' \\
  --data-raw '{"__type":"FindItemJsonRequest:#Exchange"}'`

test('Chrome bash cURL with -b, continuations and --data-raw', () => {
  const m = parseOwaCurl(chromeBash, fixedNow)
  assert.equal(m.host, 'outlook.office.com')
  assert.equal(m.path, '/owa/service.svc')
  assert.equal(m.headers.cookie, COOKIE)
  assert.equal(m.headers['x-owa-canary'], 'CANARY-HEADER')
  assert.equal(m.headers['x-anchormailbox'], 'PUID:1003@tenant.example')
  assert.equal(m.anchorMailbox, 'PUID:1003@tenant.example')
  assert.equal(m.headers.authorization, 'Bearer TOKEN-SYNTHETIC')
  assert.equal(m.headers['user-agent'], undefined)
  assert.equal(m.headers.accept, undefined)
  assert.equal(m.capturedAt, '2026-12-01T10:00:00.000Z')
  assert.equal(resolveOwaActionUrl(m), 'https://outlook.office.com/owa/service.svc?app=Mail&n=12')
})

test('double quotes, $\'...\' escapes and Windows CRLF continuations', () => {
  const text = 'curl "https://outlook.office365.com/owa/service.svc?action=GetItem" \\\r\n  -H "Cookie: a=\\"1\\"; b=2" \\\r\n  -H $\'x-owa-canary: C\\x41N\\u0041RY\' \\\r\n  --data $\'{"a":"it\\\'s"}\''
  const m = parseOwaCurl(text)
  assert.equal(m.host, 'outlook.office365.com')
  assert.equal(m.headers.cookie, 'a="1"; b=2')
  assert.equal(m.headers['x-owa-canary'], 'CANARY')
})

test('Firefox variant with Cookie header and --compressed', () => {
  const text = `curl 'https://outlook.cloud.microsoft/owa/service.svc?action=FindFolder&app=Mail' --compressed -X POST -H 'User-Agent: Mozilla/5.0 Firefox/133.0' -H 'Accept: */*' -H 'Action: FindFolder' -H 'X-OWA-CANARY: FF-CANARY' -H 'Connection: keep-alive' -H 'Cookie: ${COOKIE}' --data-raw '{}'`
  const m = parseOwaCurl(text)
  assert.equal(m.host, 'outlook.cloud.microsoft')
  assert.equal(m.headers.action, 'FindFolder')
  assert.equal(m.headers['x-owa-canary'], 'FF-CANARY')
  assert.equal(m.headers.connection, undefined)
})

test('canary falls back to the X-OWA-CANARY cookie', () => {
  const m = parseOwaCurl(`curl 'https://outlook.office.com/owa/service.svc?action=X' -H 'Cookie: ${COOKIE}'`)
  assert.equal(m.headers['x-owa-canary'], 'CANARY-SYNTH')
})

function rejects(text, code, pattern) {
  assert.throws(() => parseOwaCurl(text), error => {
    assert.ok(error instanceof OwaSessionError); assert.equal(error.code, code)
    if (pattern) assert.match(error.message, pattern)
    assert.doesNotMatch(error.message, /COOKIE-SYNTHETIC|TOKEN-SYNTHETIC/)
    return true
  })
}

test('missing cookie, http, spoofed suffix, foreign sites and static assets are rejected with Chinese reasons', () => {
  rejects(`curl 'https://outlook.office.com/owa/service.svc?action=FindItem' -H 'x-owa-canary: C'`, 'cookie-missing', /Cookie/)
  rejects(`curl 'http://outlook.office.com/owa/service.svc?action=FindItem' -b '${COOKIE}'`, 'not-https', /HTTPS/)
  rejects(`curl 'https://evil-outlook.office.com.attacker.test/owa/service.svc' -b '${COOKIE}'`, 'host-denied', /不是 Outlook/)
  rejects(`curl 'https://evil-outlook.office.com/owa/service.svc' -b '${COOKIE}'`, 'host-denied')
  rejects(`curl 'https://example.com/api' -b '${COOKIE}'`, 'host-denied', /别的网站/)
  rejects(`curl 'https://outlook.office.com/owa/prem/16.0/scripts/boot.worker.js' -b '${COOKIE}'`, 'static-resource', /静态资源/)
  rejects(`curl 'https://outlook.office.com:8443/owa/service.svc' -b '${COOKIE}'`, 'url-invalid')
  rejects(`wget https://outlook.office.com/owa/service.svc`, 'curl-invalid')
  rejects(`curl 'https://outlook.office.com/owa/service.svc' -b 'unterminated`, 'curl-invalid', /单引号/)
  rejects('', 'curl-invalid')
})

test('host allowlist uses exact suffixes; attachments.office.net is allowed', () => {
  assert.equal(isAllowedOwaHost('outlook.office.com'), true)
  assert.equal(isAllowedOwaHost('eu.outlook.office.com'), true)
  assert.equal(isAllowedOwaHost('xoutlook.office.com'), false)
  assert.equal(isAllowedOwaHost('outlook.office.com.attacker.test'), false)
  const m = parseOwaCurl(`curl 'https://eur.attachments.office.net/owa/user@x/service.svc/s/GetFileAttachment?id=1' -b '${COOKIE}'`)
  assert.equal(m.host, 'eur.attachments.office.net')
  assert.equal(resolveOwaActionUrl(m), 'https://eur.attachments.office.net/owa/user@x/service.svc')
})

test('storage: 0700 dir, 0600 file, read, status without secrets, mark expired, delete', () => {
  const m = parseOwaCurl(chromeBash, fixedNow)
  writeOwaSession('work', m, { home })
  const file = owaSessionFile('work', { home })
  assert.equal(dirname(file), owaSessionDir({ home }))
  if (!windows) {
    assert.equal(statSync(file).mode & 0o777, 0o600)
    assert.equal(statSync(dirname(file)).mode & 0o777, 0o700)
  }
  assert.deepEqual(readdirSync(dirname(file)).filter(n => n.endsWith('.tmp')), [])
  assert.deepEqual(readOwaSession('work', { home }), m)
  const status = owaSessionStatus('work', { home, now: () => new Date('2026-12-01T12:00:00Z') })
  assert.equal(status.exists, true); assert.equal(status.valid, true); assert.equal(status.hasCanary, true)
  assert.equal(status.hasAuthorization, true); assert.equal(status.possiblyExpired, false); assert.equal(status.ageMs, 2 * 3600 * 1000)
  assert.doesNotMatch(JSON.stringify(status), /COOKIE-SYNTHETIC|TOKEN-SYNTHETIC|CANARY-HEADER/)
  assert.equal(owaSessionStatus('work', { home, now: () => new Date('2026-12-03T12:00:00Z') }).possiblyExpired, true)
  markOwaSessionExpired('work', { home, now: fixedNow })
  const expired = owaSessionStatus('work', { home, now: fixedNow })
  assert.equal(expired.possiblyExpired, true); assert.equal(expired.expiredAt, '2026-12-01T10:00:00.000Z')
  assert.equal(readOwaSession('other', { home }), undefined)
  assert.equal(owaSessionStatus('other', { home }).exists, false)
  assert.equal(deleteOwaSession('work', { home }), true)
  assert.equal(deleteOwaSession('work', { home }), false)
  assert.equal(readOwaSession('work', { home }), undefined)
})

test('damaged or tampered files are reported as session-corrupt without leaking contents', () => {
  const file = owaSessionFile('broken', { home })
  mkdirSync(dirname(file), { recursive: true })
  writeFileSync(file, '{not json COOKIE-SYNTHETIC', { mode: 0o600 })
  assert.throws(() => readOwaSession('broken', { home }), e => e.code === 'session-corrupt' && !/COOKIE-SYNTHETIC/.test(e.message))
  assert.deepEqual(owaSessionStatus('broken', { home }), { exists: true, valid: false, possiblyExpired: true, hasCanary: false, hasAuthorization: false })
  const m = parseOwaCurl(chromeBash)
  writeFileSync(file, JSON.stringify({ version: 1, account: 'broken', material: { ...m, url: 'https://attacker.test/owa/service.svc' } }))
  assert.throws(() => readOwaSession('broken', { home }), e => e.code === 'session-corrupt')
  // A file copied from another account is refused.
  writeFileSync(file, JSON.stringify({ version: 1, account: 'someone-else', material: m }))
  assert.throws(() => readOwaSession('broken', { home }), e => e.code === 'session-corrupt')
  // Writing invalid material is refused before touching disk.
  assert.throws(() => writeOwaSession('bad', { ...m, headers: {} }, { home }), e => e.code === 'session-corrupt')
})

test('account names are made path-safe and collision-free', () => {
  const name = owaSessionFileName('../../etc/passwd')
  assert.doesNotMatch(name, /[\\/]|\.\./)
  assert.match(name, /^etc_passwd-[0-9a-f]{16}\.json$/)
  assert.notEqual(owaSessionFileName('a/b'), owaSessionFileName('a_b'))
  assert.match(owaSessionFileName('工作邮箱'), /^[0-9a-f]{16}\.json$/)
  assert.equal(owaSessionFileName('work'), owaSessionFileName('work'))
  const m = parseOwaCurl(chromeBash)
  writeOwaSession('../escape', m, { home })
  assert.equal(dirname(owaSessionFile('../escape', { home })), owaSessionDir({ home }))
  assert.deepEqual(readOwaSession('../escape', { home }), m)
  assert.ok(basename(owaSessionFile('..', { home })).endsWith('.json'))
  assert.throws(() => owaSessionFileName(''), e => e.code === 'account-invalid')
  assert.throws(() => owaSessionFileName('a\0b'), e => e.code === 'account-invalid')
  assert.ok(readFileSync(owaSessionFile('../escape', { home }), 'utf8').includes('"account":"../escape"'))
})
