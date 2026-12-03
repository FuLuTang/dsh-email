import test from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { runInNewContext } from 'node:vm'

// Outlook on the web account card against the generated browser bundle.
// Same rendering approach as outlook-flow-ui.test.mjs: run lib/client.js in a vm with a minimal React stub.
const source = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')

function editor(props, fetchImpl) {
  const slots = []
  let cursor = 0
  const react = {
    createElement: (type, props, ...children) => ({ type, props: props ?? {}, children: children.flat(Infinity) }),
    Fragment: 'fragment',
    useState(initial) {
      const index = cursor++
      if (!(index in slots)) slots[index] = typeof initial === 'function' ? initial() : initial
      return [slots[index], value => { slots[index] = typeof value === 'function' ? value(slots[index]) : value }]
    },
    useRef(initial) { const index = cursor++; return slots[index] ??= { current: initial } },
    useEffect() {},
  }
  let client
  runInNewContext(source.replace('return module.exports;', 'module.exports.editors = { AccountCardsEditor }; return module.exports;'), {
    console,
    fetch: fetchImpl ?? (async () => { throw new Error('unexpected request') }),
    window: { __ModuleLoader__: { load({ factory }) { client = factory(() => react) } } },
  })
  const render = () => { cursor = 0; return client.editors.AccountCardsEditor(props) }
  const find = (node, predicate) => {
    if (!node || typeof node !== 'object') return undefined
    if (predicate(node)) return node
    for (const child of node.children ?? []) { const found = find(child, predicate); if (found) return found }
  }
  const hasText = (node, pattern) => Boolean(find(node, n => n.children.some(v => typeof v === 'string' && pattern.test(v))))
  const className = (node, name) => new RegExp('(^|\\s)' + name + '(\\s|$)').test(node.props?.className ?? '')
  const open = () => find(render(), n => n.type === 'button' && n.children.includes('编辑')).props.onClick()
  const providerSelect = () => find(render(), n => n.type === 'select' && n.props['aria-label'] === '服务商')
  const panel = () => {
    const node = find(render(), n => typeof n.type === 'function' && n.type.name === 'OwaConnectPanel')
    return node ? node.type(node.props) : undefined
  }
  return { render, find, hasText, className, open, providerSelect, panel }
}

// Click handlers start async work without returning it; let it settle.
const settle = () => new Promise(resolve => setImmediate(resolve))

const owaCard = extra => ({ name: 'school', provider: 'owa', user: 'student@school.example', ...extra })

test('the provider list offers Outlook on the web and choosing it hides IMAP/SMTP and credential fields', () => {
  const saves = []
  const view = editor({
    detail: { list: [{ name: 'school', user: 'student@school.example', imap: { host: 'imap.corp.example', port: 993, secure: true }, smtp: { host: 'smtp.corp.example', port: 465, secure: true } }] },
    onAutoSave: (...args) => saves.push(args),
  })
  view.open()
  const option = view.find(view.providerSelect(), n => n.type === 'option' && n.props.value === 'owa')
  assert.ok(option, 'owa is in the provider dropdown')
  assert.deepEqual(option.children, ['Outlook 网页（实验）'])
  assert.ok(view.find(view.render(), n => n.type === 'input' && n.props.placeholder === 'imap.corp.example'), 'custom server shows its IMAP endpoint first')
  assert.ok(view.find(view.render(), n => n.type === 'input' && n.props.type === 'password'), 'custom server shows a password field first')

  view.providerSelect().props.onChange({ target: { value: 'owa' } })
  const tree = view.render()
  assert.equal(saves.at(-1)?.[0]?.[0]?.provider, 'owa', 'the account is saved with provider owa')
  assert.equal(saves.at(-1)?.[0]?.[0]?.imap, undefined, 'no IMAP endpoint is written')
  assert.equal(saves.at(-1)?.[0]?.[0]?.smtp, undefined, 'no SMTP endpoint is written')
  assert.equal(saves.at(-1)?.[0]?.[0]?.receiveProtocol, undefined, 'no receive protocol is pinned')
  assert.equal(view.find(tree, n => n.type === 'input' && /corp\.example/.test(n.props.placeholder ?? '')), undefined, 'IMAP/SMTP host fields are hidden')
  assert.equal(view.find(tree, n => n.type === 'input' && n.props.type === 'number'), undefined, 'port fields are hidden')
  assert.equal(view.find(tree, n => n.type === 'input' && n.props.type === 'password'), undefined, 'password field is hidden')
  assert.equal(view.find(tree, n => n.type === 'select' && /登录方式|认证方式/.test(n.props['aria-label'] ?? '')), undefined, 'no OAuth/auth-kind selector')
  assert.equal(view.find(tree, n => n.type === 'details' && view.className(n, 'dshe-advanced-box')), undefined, 'IMAP advanced settings are hidden')
  assert.equal(view.find(tree, n => typeof n.type === 'function' && n.type.name === 'OauthLoginPanel'), undefined, 'no OAuth panel or client id')
  assert.ok(view.find(tree, n => n.type === 'button' && n.children.includes('检查会话')), 'Test connection becomes Check session')
  assert.ok(view.find(tree, n => view.className(n, 'dshe-owa-badge') && n.children.includes('未连接')))

  const panel = view.panel()
  assert.ok(panel, 'the connection panel appears')
  assert.equal(panel.props['aria-label'], 'Outlook 网页连接')
  const steps = view.find(panel, n => n.type === 'ol' && view.className(n, 'dshe-owa-steps'))
  assert.ok(steps, 'the step guide is shown while not connected')
  assert.ok(steps.children.length >= 3 && steps.children.length <= 4)
  assert.ok(view.hasText(steps, /复制为 cURL/))
  const box = view.find(panel, n => n.type === 'textarea' && view.className(n, 'dshe-owa-curl'))
  assert.match(box.props.placeholder, /在此粘贴从 Chrome\/Edge DevTools 复制的 cURL（以 curl 'https:\/\/outlook…' 开头）/)
  assert.equal(view.find(panel, n => n.type === 'button' && view.className(n, 'dshe-owa-connect')).props.disabled, true, 'Connect waits for a paste')
  assert.ok(view.hasText(panel, /只保存在本机/) && view.hasText(panel, /重新复制一次 cURL/) && view.hasText(panel, /不要发给别人/), 'privacy notice')
  assert.equal(view.find(panel, n => view.className(n, 'dshe-owa-disconnect')), undefined)
})

test('a connected account shows the capture time and a disconnect button instead of the guide', () => {
  const view = editor({ detail: { list: [owaCard({ owaConnected: true, owaCapturedAt: '2026-12-01T10:00:00Z' })] }, onAutoSave() {} })
  view.open()
  const panel = view.panel()
  assert.ok(view.className(panel, 'is-connected'))
  const status = view.find(panel, n => view.className(n, 'dshe-owa-status'))
  assert.match(status.children.join(''), /^已连接，会话获取于 .*2026/)
  assert.ok(view.find(panel, n => n.type === 'button' && view.className(n, 'dshe-owa-disconnect') && n.props['aria-label'] === '断开 Outlook 网页会话' && n.children.includes('断开')))
  assert.equal(view.find(panel, n => n.type === 'ol'), undefined, 'no step guide once connected')
  assert.equal(view.find(panel, n => n.type === 'textarea'), undefined, 'no paste box once connected')
  assert.ok(view.find(view.render(), n => view.className(n, 'dshe-owa-badge') && n.children.includes('已连接')))
})

test('a disconnected account shows the backend hint and the step guide', () => {
  const view = editor({ detail: { list: [owaCard({ owaConnected: false, owaHint: '会话已过期，请重新复制 cURL。' })] }, onAutoSave() {} })
  view.open()
  const panel = view.panel()
  assert.ok(view.find(panel, n => view.className(n, 'dshe-owa-hint') && n.children.includes('会话已过期，请重新复制 cURL。')))
  assert.ok(view.find(panel, n => n.type === 'ol' && view.className(n, 'dshe-owa-steps')))
  assert.ok(view.find(panel, n => n.type === 'textarea'))
})

test('Check session without a session explains what to do and sends nothing', async () => {
  let tested = 0
  const view = editor({ detail: { list: [owaCard()] }, onAutoSave() {}, onTest: async () => { tested++; return {} } })
  await view.find(view.render(), n => n.type === 'button' && n.children.includes('检查会话')).props.onClick()
  assert.equal(tested, 0)
  assert.ok(view.hasText(view.render(), /还没有连接 Outlook 网页会话/))
})

test('Connect posts owaConnect and Disconnect posts owaDisconnect on the settings route', async () => {
  const requests = []
  let reply = { ok: true, connected: true, capturedAt: '2026-12-02T08:30:00Z' }
  const fetchImpl = async (url, init) => {
    requests.push({ url, body: JSON.parse(init.body) })
    return { ok: true, status: 200, json: async () => reply }
  }
  const view = editor({ detail: { list: [owaCard()] }, onAutoSave: async () => {} }, fetchImpl)
  view.open()
  const curl = "curl 'https://outlook.office.com/owa/service.svc?action=GetItem' -H 'cookie: x=1'"
  view.find(view.panel(), n => n.type === 'textarea').props.onChange({ target: { value: curl } })
  const connect = view.find(view.panel(), n => n.type === 'button' && view.className(n, 'dshe-owa-connect'))
  assert.equal(connect.props.disabled, false)
  connect.props.onClick()
  await settle()
  assert.equal(requests.length, 1)
  assert.equal(requests[0].url, 'api/dsh-email/settings')
  assert.deepEqual(requests[0].body, { action: 'owaConnect', account: 'school', curl })
  let panel = view.panel()
  assert.match(view.find(panel, n => view.className(n, 'dshe-owa-status')).children.join(''), /^已连接，会话获取于/)

  reply = { ok: true, connected: false }
  view.find(panel, n => view.className(n, 'dshe-owa-disconnect')).props.onClick()
  await settle()
  assert.deepEqual(requests[1].body, { action: 'owaDisconnect', account: 'school' })
  panel = view.panel()
  assert.ok(view.find(panel, n => n.type === 'ol' && view.className(n, 'dshe-owa-steps')), 'back to the guide after disconnecting')
  assert.equal(view.find(panel, n => n.type === 'textarea').props.value, '', 'the pasted session is not kept in the form')
})

test('a failed connect shows the backend message and keeps the paste for another try', async () => {
  const fetchImpl = async () => ({ ok: true, status: 200, json: async () => ({ ok: false, message: '这段 cURL 里没有登录 Cookie' }) })
  const view = editor({ detail: { list: [owaCard()] }, onAutoSave: async () => {} }, fetchImpl)
  view.open()
  view.find(view.panel(), n => n.type === 'textarea').props.onChange({ target: { value: "curl 'https://outlook.office.com/owa/service.svc?action=X'" } })
  view.find(view.panel(), n => view.className(n, 'dshe-owa-connect')).props.onClick()
  await settle()
  const panel = view.panel()
  assert.ok(view.find(panel, n => view.className(n, 'dshe-owa-error') && n.props.role === 'alert' && view.hasText(n, /没有登录 Cookie/)))
  assert.ok(view.find(panel, n => n.type === 'ol'), 'still not connected')
  assert.match(view.find(panel, n => n.type === 'textarea').props.value, /^curl /)
})
