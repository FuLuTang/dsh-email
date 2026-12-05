import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { EmailService, OwaSessionExpiredError, resolveEmailSettings } from '../lib/index.js'

const SESSION = {
  url: 'https://outlook.office.com/owa/service.svc?action=FindItem&app=Mail',
  host: 'outlook.office.com',
  path: '/owa/service.svc',
  headers: { cookie: 'X-OWA-CANARY=synthetic-canary-value-123; other=synthetic-cookie-value-456', 'x-owa-canary': 'synthetic-canary-value-123' },
  capturedAt: '2026-12-01T10:00:00.000Z',
}

const FOLDERS = [
  { id: 'root-id', name: 'Top of Information Store', distinguishedId: 'msgfolderroot' },
  { id: 'inbox-id', name: 'Boîte de réception', parentId: 'root-id', distinguishedId: 'inbox', unread: 2, total: 3 },
  { id: 'sent-id', name: 'Éléments envoyés', parentId: 'root-id', distinguishedId: 'sentitems', total: 1 },
  { id: 'archive-id', name: 'Archive', parentId: 'root-id', distinguishedId: 'archive' },
  { id: 'child-id', name: 'Cours', parentId: 'inbox-id', unread: 0, total: 0 },
]

const SUMMARY = {
  itemId: 'AAMk-item-1', changeKey: 'ck1', subject: 'Partiel', from: { name: 'Prof', address: 'prof@univ.example' },
  displayTo: 'Étudiant', received: '2026-12-01T09:00:00Z', isRead: false, hasAttachments: true, flagged: false, size: 2048,
}
const DETAIL = {
  ...SUMMARY,
  to: [{ name: 'Étudiant', address: 'student@univ.example' }],
  cc: [{ address: 'ta@univ.example' }],
  bcc: [], replyTo: [],
  body: { type: 'html', value: '<p>Bonjour,<br>le partiel est <b>lundi</b>.</p>' },
  attachments: [{ attachmentId: 'att-1', name: 'sujet.pdf', contentType: 'application/pdf', size: 5, isInline: false, kind: 'file' }],
}

function fakeClient(overrides = {}) {
  const calls = []
  const record = (name, value) => (session, options, signal) => {
    calls.push({ name, session, options, signal })
    return typeof value === 'function' ? value(options) : value
  }
  const client = {
    findFolders: record('findFolders', async () => FOLDERS),
    findItems: record('findItems', async () => ({ items: [SUMMARY], offset: 0, more: false })),
    findItemsByQuery: record('findItemsByQuery', async () => ({ items: [SUMMARY], offset: 0, more: true })),
    getItem: record('getItem', async () => structuredClone(DETAIL)),
    updateItem: record('updateItem', async options => ({ itemId: options.itemId })),
    moveItem: record('moveItem', async () => ({ itemId: 'AAMk-moved' })),
    createItem: record('createItem', async () => ({})),
    getAttachment: record('getAttachment', async () => ({ attachmentId: 'att-1', name: 'sujet.pdf', contentType: 'application/pdf', size: 5, isInline: false, content: Buffer.from('%PDF-'), kind: 'file' })),
    ...overrides,
  }
  return { client, calls }
}

function service(t, { client, session = () => SESSION, expired, extra = {} } = {}) {
  const settings = resolveEmailSettings({ accounts: { school: { provider: 'owa', user: 'student@univ.example' } }, ...extra })
  const svc = new EmailService(settings, { owa: { client, session, ...(expired ? { expired } : {}) } })
  t.after(() => svc.dispose())
  return svc
}

const LISTED_KEYS = ['date', 'flagged', 'from', 'hasAttachments', 'seen', 'size', 'subject', 'uid']

test('list returns the IMAP/AgentMail list shape with opaque string uids', async t => {
  const { client, calls } = fakeClient()
  const result = await service(t, { client }).list('school', '', 20, 0, false)
  assert.equal(result.account, 'school')
  assert.equal(result.folder, 'INBOX')
  assert.equal(result.uidValidity, 0)
  assert.equal(result.count, 3, 'an unfiltered listing reports the folder total')
  assert.equal(result.countExact, true)
  assert.equal(result.hasMore, false)
  assert.deepEqual(Object.keys(result.messages[0]).sort(), LISTED_KEYS)
  assert.deepEqual(result.messages[0], {
    uid: 'AAMk-item-1', date: '2026-12-01T09:00:00.000Z', from: [{ name: 'Prof', address: 'prof@univ.example' }],
    subject: 'Partiel', seen: false, flagged: false, size: 2048, hasAttachments: true,
  })
  const find = calls.find(c => c.name === 'findItems')
  assert.equal(find.options.folderId, 'inbox-id', 'the real folder id from FindFolder is used')
  assert.equal(find.session, SESSION)
})

test('list with unreadOnly/since forwards filters and does not claim the folder total', async t => {
  const { client, calls } = fakeClient({ findItems: async () => ({ items: [SUMMARY], offset: 0, more: true }) })
  const since = new Date('2026-11-01T00:00:00Z')
  const result = await service(t, { client }).list('school', 'Sent', 1, 5, true, since)
  assert.equal(result.folder, 'Sent')
  assert.equal(result.countExact, false)
  assert.equal(result.hasMore, true)
  assert.equal(result.count, 7)
  void calls
})

test('folders map distinguished folders to IMAP-style paths and nest children', async t => {
  const { client } = fakeClient()
  const result = await service(t, { client }).folders('school', false)
  const byPath = Object.fromEntries(result.folders.map(f => [f.path, f]))
  assert.equal(byPath.INBOX.specialUse, '\\Inbox')
  assert.equal(byPath.INBOX.unseen, 2)
  assert.equal(byPath.Sent.specialUse, '\\Sent')
  assert.equal(byPath['INBOX/Cours'].parentPath, 'INBOX')
  assert.equal(byPath['INBOX/Cours'].name, 'Cours')
  for (const row of result.folders) assert.deepEqual(Object.keys(row).filter(k => k !== 'unseen').sort(), ['delimiter', 'name', 'parentPath', 'path', 'specialUse', 'subscribed'])
})

test('read matches the AgentMail read shape and marks read on open by default', async t => {
  const { client, calls } = fakeClient()
  const message = await service(t, { client }).read('school', 'AAMk-item-1', '')
  for (const key of ['account', 'uid', 'folder', 'date', 'from', 'to', 'cc', 'subject', 'text', 'truncated', 'seen', 'attachments'])
    assert.ok(key in message, key)
  assert.equal(message.uid, 'AAMk-item-1')
  assert.equal(message.folder, 'INBOX')
  assert.match(message.text, /partiel est lundi/)
  assert.ok(message.rich, 'HTML bodies carry the inert rich tree')
  assert.deepEqual(message.to, [{ name: 'Étudiant', address: 'student@univ.example' }])
  assert.deepEqual(message.cc, [{ address: 'ta@univ.example' }])
  assert.deepEqual(message.attachments, [{ filename: 'sujet.pdf', contentType: 'application/pdf', size: 5, part: 'att-1' }])
  assert.equal(message.seen, true)
  assert.equal(message.markedRead, true)
  const update = calls.find(c => c.name === 'updateItem')
  assert.deepEqual(update.options, { itemId: 'AAMk-item-1', isRead: true })
})

test('markReadOnOpen=false leaves the message unread', async t => {
  const { client, calls } = fakeClient()
  const message = await service(t, { client, extra: { markReadOnOpen: false } }).read('school', 'AAMk-item-1', '')
  assert.equal(message.seen, false)
  assert.equal(message.markedRead, undefined)
  assert.equal(calls.some(c => c.name === 'updateItem'), false)
})

test('a failed mark-read keeps the body', async t => {
  const { client } = fakeClient({ updateItem: async () => { throw new Error('boom') } })
  const message = await service(t, { client }).read('school', 'AAMk-item-1', '')
  assert.equal(message.seen, false)
  assert.match(message.text, /lundi/)
})

test('search returns the API search shape', async t => {
  const { client, calls } = fakeClient()
  const svc = service(t, { client })
  const result = await svc.search('school', 'partiel', '', 10, 0)
  assert.equal(result.query, 'partiel')
  assert.equal(result.searchSource, 'api')
  assert.equal(result.order, 'relevance')
  assert.equal(result.offset, 0)
  assert.equal(result.hasMore, true)
  assert.deepEqual(Object.keys(result.messages[0]).sort(), LISTED_KEYS)
  assert.deepEqual(calls.find(c => c.name === 'findItemsByQuery').options, { folderId: 'inbox-id', query: 'partiel', limit: 10, offset: 0 })
  await assert.rejects(async () => svc.search('school', 'x', '', 10, 0, undefined, undefined, undefined, { headerScanOffset: 5 }), /offset 分页/)
})

test('an account without a session explains how to connect', async t => {
  const { client, calls } = fakeClient()
  const svc = service(t, { client, session: () => undefined })
  await assert.rejects(svc.list('school', '', 10, 0, false), error => {
    assert.equal(error.code, 'owa-not-connected')
    assert.match(error.message, /尚未连接/)
    assert.match(error.message, /cURL/)
    return true
  })
  assert.equal(calls.length, 0)
})

test('an expired session becomes an actionable error and flags the store', async t => {
  const flagged = []
  const { client } = fakeClient({ findFolders: async () => { throw new OwaSessionExpiredError('HTTP 440') } })
  const svc = service(t, { client, expired: name => flagged.push(name) })
  await assert.rejects(svc.folders('school', false), error => {
    assert.equal(error.code, 'session-expired')
    assert.match(error.message, /会话已失效/)
    assert.match(error.message, /复制为 cURL/)
    return true
  })
  assert.deepEqual(flagged, ['school'])
})

test('client errors never echo session header values', async t => {
  const { client } = fakeClient({ getItem: async () => { throw new Error('server said synthetic-canary-value-123 is odd') } })
  await assert.rejects(service(t, { client }).read('school', 'AAMk-item-1', ''), error => {
    assert.doesNotMatch(error.message, /synthetic-canary-value-123/)
    return true
  })
})

test('send builds a new-message request body', async t => {
  const { client, calls } = fakeClient()
  const result = await service(t, { client }).send('school', 'Alice <alice@example.com>', 'Bonjour', 'Salut', 'bob@example.com', [])
  const create = calls.find(c => c.name === 'createItem')
  assert.deepEqual(create.options, { to: ['alice@example.com'], cc: ['bob@example.com'], subject: 'Bonjour', bodyText: 'Salut', attachments: [], mode: 'new' })
  assert.deepEqual(result.accepted, ['alice@example.com', 'bob@example.com'])
  assert.match(result.response, /Outlook 网页已接受提交/)
})

test('send carries file attachments as bytes', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'owa-send-'))
  t.after(() => rm(dir, { recursive: true, force: true }))
  const file = join(dir, 'note.txt')
  await (await import('node:fs/promises')).writeFile(file, 'hello')
  const { client, calls } = fakeClient()
  await service(t, { client }).send('school', 'alice@example.com', 'Pièce', 'voir PJ', undefined, [file])
  const [attachment] = calls.find(c => c.name === 'createItem').options.attachments
  assert.equal(attachment.name, 'note.txt')
  assert.equal(Buffer.from(attachment.bytes).toString(), 'hello')
})

test('reply threads through the server and sends only the new text', async t => {
  const { client, calls } = fakeClient()
  const result = await service(t, { client }).reply('school', '', 'AAMk-item-1', 'reply', 'Merci !', '', undefined)
  const create = calls.find(c => c.name === 'createItem')
  assert.equal(create.options.mode, 'reply')
  assert.equal(create.options.inReplyTo, 'AAMk-item-1')
  assert.deepEqual(create.options.to, ['prof@univ.example'])
  assert.equal(create.options.subject, 'Re: Partiel')
  assert.equal(create.options.bodyText, 'Merci !', 'the server appends the quoted original itself')
  assert.equal(calls.some(c => c.name === 'updateItem'), false, 'replying does not mark the original read')
  assert.equal(result.mode, 'reply')
  assert.equal(result.originalUid, 'AAMk-item-1')
  assert.equal(result.subject, 'Re: Partiel')
})

test('reply-all excludes the account itself and forward needs a recipient', async t => {
  const { client, calls } = fakeClient()
  const svc = service(t, { client })
  await svc.reply('school', '', 'AAMk-item-1', 'reply-all', 'OK', '', undefined)
  const all = calls.filter(c => c.name === 'createItem').at(-1).options
  assert.equal(all.mode, 'reply-all')
  assert.deepEqual(all.to, ['prof@univ.example'])
  assert.deepEqual(all.cc, ['ta@univ.example'])
  await svc.reply('school', '', 'AAMk-item-1', 'forward', 'FYI', 'carol@example.com', undefined)
  const fwd = calls.filter(c => c.name === 'createItem').at(-1).options
  assert.equal(fwd.mode, 'forward')
  assert.equal(fwd.inReplyTo, 'AAMk-item-1')
  assert.deepEqual(fwd.to, ['carol@example.com'])
  assert.equal(fwd.subject, 'Fwd: Partiel')
  await assert.rejects(svc.reply('school', '', 'AAMk-item-1', 'forward', 'FYI', '', undefined), /to/)
})

test('prepared replies (approval/drafts) also go out as server responses', async t => {
  const { client, calls } = fakeClient()
  const svc = service(t, { client })
  const prepared = await svc.prepareReply('school', '', 'AAMk-item-1', 'reply', 'Bien reçu', '')
  assert.equal(prepared.text, 'Bien reçu')
  assert.equal(calls.some(c => c.name === 'updateItem'), false)
  await svc.sendPrepared(prepared.account, prepared.to, prepared.subject, prepared.text, prepared.cc, [], undefined, prepared.reply, prepared.html)
  const create = calls.find(c => c.name === 'createItem').options
  assert.equal(create.mode, 'reply')
  assert.equal(create.inReplyTo, 'AAMk-item-1')
})

test('mark maps read/star/move onto UpdateItem and MoveItem', async t => {
  const { client, calls } = fakeClient()
  const svc = service(t, { client })
  const star = await svc.mark('school', '', 'AAMk-item-1', 'star')
  assert.deepEqual(calls.find(c => c.name === 'updateItem').options, { itemId: 'AAMk-item-1', flag: true })
  assert.equal(star.flagged, true)
  assert.equal(star.seen, false, 'the unchanged read state is reported from the server')
  const unread = await svc.mark('school', '', 'AAMk-item-1', 'unread')
  assert.equal(unread.seen, false)
  const moved = await svc.mark('school', 'INBOX', 'AAMk-item-1', 'move', 'Archive')
  assert.deepEqual(calls.find(c => c.name === 'moveItem').options, { itemId: 'AAMk-item-1', destinationFolderId: 'archive-id' })
  assert.equal(moved.movedTo, 'Archive')
  assert.equal(moved.movedItemId, 'AAMk-moved')
  await assert.rejects(svc.mark('school', 'INBOX', 'AAMk-item-1', 'move', 'Nowhere'), /文件夹不存在/)
})

test('downloadAttachment writes the bytes to the download folder', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'owa-dl-'))
  t.after(() => rm(dir, { recursive: true, force: true }))
  const { client, calls } = fakeClient()
  const result = await service(t, { client, extra: { downloadDir: dir } }).downloadAttachment('school', '', 'AAMk-item-1', 0)
  assert.equal(result.filename, 'sujet.pdf')
  assert.equal(result.size, 5)
  assert.equal(await readFile(result.path, 'utf8'), '%PDF-')
  assert.equal(calls.find(c => c.name === 'getAttachment').options.attachmentId, 'att-1')
})

test('watch sets a baseline, then reports only new unread items', async t => {
  let items = [SUMMARY]
  const { client } = fakeClient({ findItems: async () => ({ items, offset: 0, more: false }) })
  const svc = service(t, { client })
  const first = await svc.watchApi('school', '', 20, 'tool')
  assert.equal(first.firstRun, true)
  assert.equal(first.newCount, 0)
  items = [{ ...SUMMARY, itemId: 'AAMk-item-2', subject: 'Nouveau' }, SUMMARY]
  const second = await svc.watchApi('school', '', 20, 'tool')
  assert.equal(second.firstRun, false)
  assert.equal(second.newCount, 1)
  assert.equal(second.messages[0].uid, 'AAMk-item-2')
  const third = await svc.watchApi('school', '', 20, 'tool')
  assert.equal(third.newCount, 0)
})

test('IMAP-only operations explain what Outlook web does not support', async t => {
  const { client } = fakeClient()
  const svc = service(t, { client })
  assert.throws(() => svc.createFolder('school', 'X'), /Outlook 网页通道暂不支持新建文件夹/)
  assert.throws(() => svc.renameFolder('school', 'X', 'Y'), /暂不支持重命名文件夹/)
  assert.throws(() => svc.previewTrash('school', 'INBOX', [1]), /暂不支持批量移入废纸篓/)
  assert.throws(() => svc.unseenUids('school', 'INBOX'), /独立的新邮件游标/)
  assert.throws(() => svc.fetchByUids('school', 'INBOX', [1]), /itemId/)
})

test('email_read with markRead false leaves an OWA message unread even with markReadOnOpen on', async t => {
  const { buildEmailTools } = await import('../lib/tools.js')
  const { client, calls } = fakeClient()
  const svc = service(t, { client })
  const tools = buildEmailTools({ getPool: () => svc, getEffectiveSettings: () => ({}) })
  const message = await tools.find(tool => tool.name === 'email_read').execute({ account: 'school', uid: 'AAMk-item-1', markRead: false })
  assert.equal(message.seen, false)
  assert.equal(message.markedRead, undefined)
  assert.equal(calls.some(c => c.name === 'updateItem'), false)
})
