/**
 * An OAuth mailbox whose mail is *sent* through a different relay.
 *
 * Reported on a university account: IMAP is Exchange Online (OAuth, signed in
 * through the Thunderbird compatibility mode) but SMTP is the school's own
 * server, which only takes a login and password. The plugin used to offer that
 * relay an XOAUTH2 token, got `535 5.7.8 ... Invalid authentication mechanism`
 * and told the user to sign in to Microsoft again, which can never help.
 *
 * Everything is mocked and the token file lives in a temporary DSH_HOME.
 */
import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdtempSync, rmSync, writeFileSync, mkdirSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'

const HOME = mkdtempSync(join(tmpdir(), 'dsh-email-smtp-login-'))
process.env.DSH_HOME = HOME

const { EmailPool, oauth2TokenFile, resolveEmailSettings, smtpAuthOf, smtpUsesOAuth } = await import('../lib/index.js')

test.after(() => rmSync(HOME, { recursive: true, force: true }))

const THUNDERBIRD_ID = '9e5f94bc-e8a4-4e73-b8be-63364c29d753'

function writeTokens(accounts) {
  const file = oauth2TokenFile()
  mkdirSync(dirname(file), { recursive: true })
  writeFileSync(file, JSON.stringify({ version: 1, accounts }), { mode: 0o600 })
}

const signedIn = user => ({
  user, clientId: THUNDERBIRD_ID, refreshToken: 'refresh-1', accessToken: 'access-1',
  expiresAt: Date.now() + 3600_000, mailboxVerified: true,
})

/** The shape of the reported account, with the secret replaced. */
const school = extra => `school:
  user: student@school.example
  imap: { host: outlook.office365.com, port: 993, secure: true }
  smtp: { host: smtp.school.example, port: 465, secure: true }
  authUser: student
  password: relay-secret
  oauthProvider: microsoft
  oauthFlow: thunderbird
${extra ?? ''}`

const settingsOf = yaml => resolveEmailSettings({ accountsYaml: yaml })

test('an OAuth mailbox with a foreign SMTP relay signs in to the relay with its password', () => {
  const cfg = settingsOf(school()).accounts.get('school')
  assert.equal(cfg.authKind, 'oauth2', 'receiving still uses the OAuth token')
  assert.equal(smtpUsesOAuth(cfg), false)
  assert.deepEqual(smtpAuthOf(cfg, 'a-token-that-must-not-be-used'), { user: 'student', pass: 'relay-secret' })
  assert.equal(cfg.authPassword, '', 'the IMAP side still never carries a password')
  assert.equal(cfg.password, '')
})

test('Microsoft and Google SMTP hosts keep using the token, with no password involved', () => {
  for (const host of ['smtp.office365.com', 'SMTP-Mail.Outlook.com', 'smtp.gmail.com']) {
    const cfg = settingsOf(`work:
  user: me@outlook.com
  imap: { host: outlook.office365.com, port: 993, secure: true }
  smtp: { host: ${host}, port: 587, secure: false }
  password: stale-leftover
  oauthProvider: microsoft
`).accounts.get('work')
    assert.equal(smtpUsesOAuth(cfg), true, host)
    assert.deepEqual(smtpAuthOf(cfg, 'tok'), { type: 'OAuth2', user: 'me@outlook.com', accessToken: 'tok' }, host)
  }
})

test('a plain Outlook account behaves exactly as before', () => {
  const cfg = settingsOf('work: { provider: outlook, user: me@outlook.com, clientId: client-1 }\n').accounts.get('work')
  assert.equal(smtpUsesOAuth(cfg), true)
  assert.equal(smtpAuthOf(cfg, 'tok').type, 'OAuth2')
})

test('sending through the relay never asks for or retries with a token', async t => {
  writeTokens({ school: signedIn('student@school.example') })
  const pool = new EmailPool(settingsOf(school()))
  t.after(() => pool.dispose())
  const auths = []
  pool.transporter = (_name, cfg, token) => {
    auths.push({ auth: smtpAuthOf(cfg, token), token })
    return { async sendMail() { return { messageId: '<ok@school.example>', accepted: ['to@x.y'], rejected: [], response: '250 OK' } }, close() {} }
  }
  const realFetch = globalThis.fetch
  globalThis.fetch = async () => assert.fail('the relay needs no Microsoft token, so nothing may be refreshed')
  try {
    const info = await pool.send('school', 'to@x.y', 'subject', 'body', undefined, [])
    assert.equal(info.accepted[0], 'to@x.y')
  } finally { globalThis.fetch = realFetch }
  assert.equal(auths.length, 1)
  assert.equal(auths[0].token, undefined)
  assert.deepEqual(auths[0].auth, { user: 'student', pass: 'relay-secret' })
})

test('a relay that rejects the password says so instead of asking for a Microsoft sign-in', async t => {
  writeTokens({ school: signedIn('student@school.example') })
  const pool = new EmailPool(settingsOf(school()))
  t.after(() => pool.dispose())
  let sends = 0
  pool.transporter = () => ({
    async sendMail() { sends++; throw new Error('Invalid login: 535 5.7.8 Error: authentication failed: Invalid authentication mechanism') },
    close() {},
  })
  await assert.rejects(pool.send('school', 'to@x.y', 'subject', 'body', undefined, []), error => {
    assert.equal(sends, 1, 'a wrong relay password is not fixed by retrying')
    assert.match(error.message, /smtp\.school\.example/, 'names the server that refused')
    assert.match(error.message, /student/, 'names the login that was tried')
    assert.doesNotMatch(error.message, /设备码|重新登录|Microsoft/, 'a Microsoft sign-in cannot help here')
    assert.ok(!error.message.includes('relay-secret'), 'never echoes the password')
    return true
  })
})

test('a foreign relay without a stored password explains what is missing', async t => {
  writeTokens({ school: signedIn('student@school.example') })
  const yaml = `school:
  user: student@school.example
  imap: { host: outlook.office365.com, port: 993, secure: true }
  smtp: { host: smtp.school.example, port: 465, secure: true }
  oauthProvider: microsoft
  oauthFlow: thunderbird
`
  const pool = new EmailPool(settingsOf(yaml))
  t.after(() => pool.dispose())
  let sends = 0
  pool.transporter = () => ({
    async sendMail() { sends++; throw new Error('Invalid login: 535 5.7.8 Error: authentication failed: Invalid authentication mechanism') },
    close() {},
  })
  const realFetch = globalThis.fetch
  globalThis.fetch = async () => assert.fail('no token refresh for a relay that cannot take one')
  try {
    await assert.rejects(pool.send('school', 'to@x.y', 'subject', 'body', undefined, []), error => {
      assert.equal(sends, 1, 'no pointless second attempt')
      assert.match(error.message, /smtp\.school\.example/)
      assert.match(error.message, /密码/, 'tells the user to add the relay login and password')
      assert.doesNotMatch(error.message, /设备码/)
      return true
    })
  } finally { globalThis.fetch = realFetch }
})

test('a relay failure that is not about credentials is passed through untouched', async t => {
  writeTokens({ school: signedIn('student@school.example') })
  const pool = new EmailPool(settingsOf(school()))
  t.after(() => pool.dispose())
  pool.transporter = () => ({ async sendMail() { throw new Error('550 5.1.1 Recipient rejected') }, close() {} })
  await assert.rejects(pool.send('school', 'to@x.y', 'subject', 'body', undefined, []), /550 5\.1\.1 Recipient rejected/)
})

