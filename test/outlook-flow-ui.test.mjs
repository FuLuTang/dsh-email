import test from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { runInNewContext } from 'node:vm'

// Account editor interactions against the generated browser bundle.
// 渲染方式同 editor-save-state.test.mjs：在 vm 里跑打包后的 lib/client.js，React 用最小桩。
const source = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
const MOZILLA_MS_ID = '9e5f94bc-e8a4-4e73-b8be-63364c29d753'
const MOZILLA_GOOGLE_ID = '406964657835-aq8lmia8j95dhl1a2bvharmfk3t1hgqj.apps.googleusercontent.com'

function editor(props) {
  const slots = []
  let cursor = 0
  const react = {
    createElement: (type, props, ...children) => ({ type, props: props ?? {}, children: children.flat(Infinity) }),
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
    window: { __ModuleLoader__: { load({ factory }) { client = factory(() => react) } } },
  })
  const render = () => { cursor = 0; return client.editors.AccountCardsEditor(props) }
  const find = (node, predicate) => {
    if (!node || typeof node !== 'object') return undefined
    if (predicate(node)) return node
    for (const child of node.children ?? []) { const found = find(child, predicate); if (found) return found }
  }
  const text = (node, pattern) => find(node, n => n.children.some(v => typeof v === 'string' && pattern.test(v)))
  const open = () => find(render(), n => n.type === 'button' && n.children.includes('编辑')).props.onClick()
  const advanced = () => find(render(), n => n.type === 'details' && /dshe-advanced-box/.test(n.props.className ?? ''))
  const toggle = () => find(render(), n => n.type === 'select' && n.props['aria-label'] === 'Outlook 登录方式')
  const compatibility = () => find(render(), n => n.type === 'input' && n.props['aria-label'] === 'Thunderbird 兼容模式')
  const panel = () => {
    const node = find(render(), n => typeof n.type === 'function' && n.type.name === 'OauthLoginPanel')
    return node ? node.type(node.props) : undefined
  }
  return { render, find, text, open, advanced, toggle, compatibility, panel }
}

const gmail = extra => ({ name: 'mail', provider: 'gmail', user: 'owner@gmail.com', authKind: 'oauth2', oauthProvider: 'google', ...extra })
const outlook = extra => ({ name: 'work', provider: 'outlook', user: 'w@outlook.com', authKind: 'oauth2', oauthProvider: 'microsoft', oauthDefaultClientId: '15dcd5aa-00dd-487f-82d7-1d2b2c299e14', ...extra })
const ownClientInput = view => view.find(view.panel(), node => node.type === 'input' && /googleusercontent/.test(node.props.placeholder || ''))

test('Outlook keeps its three sign-in choices while compatibility mode is off', () => {
  const view = editor({ detail: { list: [outlook()] }, onAutoSave() {} })
  view.open()
  assert.equal(view.compatibility().props.checked, false)
  assert.ok(view.text(view.advanced(), /仅当正常登录被所属组织拦截/), '开关旁有警示')
  assert.equal(view.advanced().props.open, false)
  assert.equal(view.toggle().props.value, '')
  assert.deepEqual([...view.toggle().children].map(option => option.props.value), ['', 'device', 'browser'])
  assert.ok(view.text(view.toggle(), /继承全局（设备码登录）/))
})

test('Outlook compatibility mode takes over the login method choice', () => {
  const saves = []
  const view = editor({ detail: { list: [outlook()] }, onAutoSave: (...args) => saves.push(args) })
  view.open()
  view.compatibility().props.onChange({ target: { checked: true } })
  assert.equal(view.compatibility().props.checked, true)
  assert.equal(view.advanced().props.open, true, '开启后高级设置展开')
  assert.equal(view.toggle(), undefined, '兼容模式开启时不显示登录方式选择器')
  assert.equal(saves.at(-1)?.[0]?.[0]?.oauthFlow, 'thunderbird', '开 → 写入 thunderbird')
  assert.ok(view.text(view.panel(), /当前使用 Thunderbird 兼容模式/))
  assert.ok(view.find(view.panel(), node => node.type === 'button' && node.children.some(value => typeof value === 'string' && /Thunderbird 兼容/.test(value))))
  assert.equal(view.find(view.panel(), node => node.type === 'input'), undefined, '无需自有应用 ID，不显示客户端输入框')
  view.compatibility().props.onChange({ target: { checked: false } })
  assert.equal(view.compatibility().props.checked, false)
  assert.equal(saves.at(-1)?.[0]?.[0]?.oauthFlow, '', '关 → 空串（后端删键）')
  assert.ok(view.toggle(), '关闭后登录方式选择器恢复')
})

test('Gmail compatibility mode hides the own application and uses Mozilla’s registration', () => {
  const view = editor({ detail: { list: [gmail({ oauthDefaultClientId: MOZILLA_GOOGLE_ID })] }, onAutoSave() {} })
  view.open()
  assert.equal(view.toggle(), undefined, 'Gmail 没有 Outlook 登录方式选择器')
  assert.equal(view.compatibility().props.checked, false)
  assert.ok(ownClientInput(view), '默认要求自己的 Google 桌面应用')
  view.compatibility().props.onChange({ target: { checked: true } })
  assert.equal(view.compatibility().props.checked, true)
  assert.equal(ownClientInput(view), undefined, '兼容模式不需要自有 Google 客户端 ID')
  assert.ok(view.text(view.panel(), new RegExp('Thunderbird 的公开客户端 ID：' + MOZILLA_GOOGLE_ID.replace(/\./g, '\\.'))))
  assert.ok(view.text(view.panel(), /当前使用 Thunderbird 兼容模式/))
  view.compatibility().props.onChange({ target: { checked: false } })
  assert.ok(ownClientInput(view), '关闭后恢复自己的 Google 桌面应用输入框')
})

test('saved compatibility mode cards open expanded and need no application id', () => {
  const outlookView = editor({ detail: { list: [outlook({ oauthFlow: 'thunderbird', oauthFlowSetting: 'thunderbird', oauthDefaultClientId: MOZILLA_MS_ID })] }, onAutoSave() {} })
  outlookView.open()
  assert.equal(outlookView.compatibility().props.checked, true)
  assert.equal(outlookView.advanced().props.open, true)
  assert.equal(outlookView.find(outlookView.panel(), node => node.type === 'input'), undefined)
  assert.ok(outlookView.text(outlookView.panel(), new RegExp(MOZILLA_MS_ID)))

  const gmailView = editor({ detail: { list: [gmail({ oauthFlow: 'thunderbird', oauthFlowSetting: 'thunderbird', oauthDefaultClientId: MOZILLA_GOOGLE_ID })] }, onAutoSave() {} })
  gmailView.open()
  assert.equal(gmailView.compatibility().props.checked, true)
  assert.equal(gmailView.advanced().props.open, true)
  assert.equal(gmailView.find(gmailView.panel(), node => node.type === 'input'), undefined)
  assert.ok(gmailView.text(gmailView.panel(), new RegExp(MOZILLA_GOOGLE_ID.replace(/\./g, '\\.'))))
})

test('password accounts do not show the compatibility switch', () => {
  const view = editor({ detail: { list: [{ name: 'local', provider: 'qq', user: 'fixture@example.test', hasPassword: true }] } })
  view.open()
  assert.equal(view.toggle(), undefined)
  assert.equal(view.compatibility(), undefined)
})
