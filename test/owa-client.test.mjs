import test from 'node:test'
import assert from 'node:assert/strict'
import { OwaClient, OwaError, OwaSessionExpiredError, owaDate, owaFolderRef, owaRecipient } from '../lib/owa-client.js'

const session = {
  url: 'https://outlook.office.com/owa/service.svc?action=FindItem&app=Mail&n=3',
  host: 'outlook.office.com', path: '/owa/service.svc',
  headers: { cookie: 'SECRET-SESSION=COOKIE-SYNTHETIC', 'x-owa-canary': 'CANARY-SYNTH', 'x-anchormailbox': 'PUID:1@t', authorization: 'Bearer TOKEN-SYNTHETIC', 'user-agent': 'dropped' },
  anchorMailbox: 'PUID:1@t', capturedAt: '2026-12-01T10:00:00.000Z',
}
const SECRET = /COOKIE-SYNTHETIC|TOKEN-SYNTHETIC|CANARY-SYNTH/

const json = (value, init = {}) => new Response(JSON.stringify(value), { status: 200, headers: { 'content-type': 'application/json; charset=utf-8' }, ...init })
const ok = extra => ({ Header: {}, Body: { ResponseMessages: { Items: [{ __type: 'X:#Exchange', ResponseClass: 'Success', ResponseCode: 'NoError', ...extra }] } } })

function mock(responder) {
  const calls = []
  const fetch = async (url, init) => {
    calls.push({ url, init, body: init.body ? JSON.parse(init.body) : undefined })
    return responder(url, init, calls.length)
  }
  return { calls, client: new OwaClient({ fetch, now: () => new Date('2026-12-02T00:00:00Z'), timeoutMs: 200 }) }
}

const findItemResponse = ok({
  __type: 'FindItemResponseMessage:#Exchange',
  RootFolder: {
    __type: 'FindItemParentWrapper:#Exchange', IndexedPagingOffset: 2, TotalItemsInView: 5, IncludesLastItemInRange: false,
    Items: [{
      __type: 'Message:#Exchange', ItemId: { __type: 'ItemId:#Exchange', Id: 'AAMk1', ChangeKey: 'CQ1' }, ItemClass: 'IPM.Note',
      Subject: '课程通知', From: { __type: 'SingleRecipientType:#Exchange', Mailbox: { __type: 'EmailAddress:#Exchange', Name: 'Prof', EmailAddress: 'prof@u.fr', RoutingType: 'SMTP' } },
      DisplayTo: 'Me', DateTimeReceived: '2026-12-01T09:30:00+01:00', DateTimeSent: '2026-12-01T08:29:00Z',
      IsRead: false, HasAttachments: true, Flag: { __type: 'FlagType:#Exchange', FlagStatus: 'Flagged' }, Size: 2048,
      ParentFolderId: { __type: 'FolderId:#Exchange', Id: 'F1' }, ConversationId: { __type: 'ItemId:#Exchange', Id: 'C1' },
    }],
  },
})

test('envelope, Action header, URL, credentials and paging', async () => {
  const { calls, client } = mock(() => json(findItemResponse))
  const page = await client.findItems(session, { folderId: 'Inbox', limit: 2, offset: 2, unreadOnly: true, since: '2026-11-01T00:00:00Z' })
  const [{ url, init, body }] = calls
  assert.equal(url, 'https://outlook.office.com/owa/service.svc?app=Mail&n=3&action=FindItem')
  assert.equal(init.method, 'POST'); assert.equal(init.redirect, 'manual')
  assert.equal(init.headers.action, 'FindItem')
  assert.equal(init.headers['content-type'], 'application/json; charset=utf-8')
  assert.equal(init.headers.cookie, session.headers.cookie)
  assert.equal(init.headers['x-owa-canary'], 'CANARY-SYNTH')
  assert.equal(init.headers['x-anchormailbox'], 'PUID:1@t')
  assert.equal(init.headers.authorization, 'Bearer TOKEN-SYNTHETIC')
  assert.equal(init.headers['user-agent'], undefined)
  assert.equal(body.__type, 'FindItemJsonRequest:#Exchange')
  assert.deepEqual(body.Header.__type, 'JsonRequestHeaders:#Exchange')
  assert.equal(body.Header.RequestServerVersion, 'Exchange2013')
  assert.equal(body.Body.__type, 'FindItemRequest:#Exchange')
  assert.deepEqual(body.Body.ParentFolderIds, [{ __type: 'DistinguishedFolderId:#Exchange', Id: 'inbox' }])
  assert.deepEqual(body.Body.Paging, { __type: 'IndexedPageView:#Exchange', BasePoint: 'Beginning', Offset: 2, MaxEntriesReturned: 2 })
  assert.equal(body.Body.Restriction.Item.__type, 'And:#Exchange')
  assert.equal(body.Body.Restriction.Item.Items[0].FieldURIOrConstant.Item.Value, 'false')
  assert.equal(body.Body.Restriction.Item.Items[1].FieldURIOrConstant.Item.Value, '2026-11-01T00:00:00.000Z')
  assert.deepEqual(page, {
    items: [{
      itemId: 'AAMk1', changeKey: 'CQ1', itemClass: 'IPM.Note', subject: '课程通知', isRead: false, hasAttachments: true, flagged: true,
      from: { name: 'Prof', address: 'prof@u.fr' }, displayTo: 'Me', received: '2026-12-01T08:30:00.000Z', sent: '2026-12-01T08:29:00.000Z',
      size: 2048, folderId: 'F1', conversationId: 'C1',
    }],
    total: 5, offset: 2, more: true,
  })
  assert.ok(!JSON.stringify(page).includes('__type'))
})

test('real folder ids use FolderId; app=Mail is added when missing', async () => {
  const { calls, client } = mock(() => json(findItemResponse))
  await client.findItems({ ...session, url: 'https://outlook.office.com/owa/service.svc' }, { folderId: 'AAMkFOLDER=' })
  assert.equal(calls[0].url, 'https://outlook.office.com/owa/service.svc?action=FindItem&app=Mail')
  assert.deepEqual(calls[0].body.Body.ParentFolderIds, [{ __type: 'FolderId:#Exchange', Id: 'AAMkFOLDER=' }])
  assert.equal(calls[0].body.Body.Restriction, undefined)
  assert.deepEqual(owaFolderRef('archive'), { __type: 'DistinguishedFolderId:#Exchange', Id: 'archive' })
})

test('GetItem response is flattened with body, recipients and attachments', async () => {
  const { calls, client } = mock(() => json(ok({
    __type: 'ItemInfoResponseMessage:#Exchange',
    Items: [{
      __type: 'Message:#Exchange', ItemId: { Id: 'AAMk1', ChangeKey: 'CQ2' }, Subject: 'Hi', IsRead: true, HasAttachments: true,
      From: { Mailbox: { Name: 'a@b.c', EmailAddress: 'a@b.c' } },
      ToRecipients: [{ __type: 'EmailAddress:#Exchange', Name: 'Me', EmailAddress: 'me@u.fr' }], CcRecipients: [],
      DateTimeReceived: '/Date(1764581400000)/', InternetMessageId: '<m1@u.fr>',
      Body: { __type: 'BodyContentType:#Exchange', BodyType: 'Text', Value: 'Bonjour' },
      Attachments: [
        { __type: 'FileAttachment:#Exchange', AttachmentId: { Id: 'ATT1' }, Name: 'a.pdf', ContentType: 'application/pdf', Size: 10, IsInline: false },
        { __type: 'ItemAttachment:#Exchange', AttachmentId: { Id: 'ATT2' }, Name: 'Fwd', Size: 20, IsInline: false },
      ],
    }],
  })))
  const message = await client.getItem(session, { itemId: 'AAMk1' })
  assert.equal(calls[0].init.headers.action, 'GetItem')
  assert.equal(calls[0].body.Body.ItemShape.BodyType, 'Text')
  assert.deepEqual(calls[0].body.Body.ItemIds, [{ __type: 'ItemId:#Exchange', Id: 'AAMk1' }])
  assert.deepEqual(message, {
    itemId: 'AAMk1', changeKey: 'CQ2', subject: 'Hi', isRead: true, hasAttachments: true, flagged: false,
    from: { address: 'a@b.c' }, received: '2025-12-01T09:30:00.000Z',
    to: [{ name: 'Me', address: 'me@u.fr' }], cc: [], bcc: [], replyTo: [],
    attachments: [
      { attachmentId: 'ATT1', name: 'a.pdf', contentType: 'application/pdf', size: 10, isInline: false, kind: 'file' },
      { attachmentId: 'ATT2', name: 'Fwd', size: 20, isInline: false, kind: 'item' },
    ],
    body: { type: 'text', value: 'Bonjour' }, internetMessageId: '<m1@u.fr>',
  })
})

test('ResponseCode errors map to Chinese messages', async () => {
  const { client } = mock(() => json({ Body: { ResponseMessages: { Items: [{ ResponseClass: 'Error', ResponseCode: 'ErrorItemNotFound', MessageText: 'The specified object was not found in the store.' }] } } }))
  await assert.rejects(client.getItem(session, { itemId: 'x' }), e => e instanceof OwaError && e.code === 'exchange'
    && e.details.responseCode === 'ErrorItemNotFound' && /邮件不存在/.test(e.message))
  const unknown = mock(() => json({ Body: { ResponseMessages: { Items: [{ ResponseClass: 'Error', ResponseCode: 'ErrorWeird', MessageText: 'detail text' }] } } }))
  await assert.rejects(unknown.client.getItem(session, { itemId: 'x' }), e => /ErrorWeird/.test(e.message) && /detail text/.test(e.message))
  const fault = mock(() => json({ Body: { ExceptionName: 'OwaSomethingException', FaultMessage: 'boom', ResponseCode: 'ErrorInternalServerError' } }))
  await assert.rejects(fault.client.getItem(session, { itemId: 'x' }), e => e.code === 'exchange' && /服务器内部错误/.test(e.message))
  const http = mock(() => new Response('oops', { status: 500, headers: { 'content-type': 'text/plain', 'x-owa-error': 'Microsoft.Exchange.Foo.BarException' } }))
  await assert.rejects(http.client.getItem(session, { itemId: 'x' }), e => e.code === 'http' && e.details.status === 500 && /BarException/.test(e.message))
})

test('401, 440, login redirects, AADSTS and InvalidCanary become session-expired', async () => {
  const cases = [
    () => new Response('', { status: 401 }),
    () => new Response('', { status: 440 }),
    () => new Response('', { status: 302, headers: { location: 'https://login.microsoftonline.com/common/oauth2/authorize' } }),
    () => new Response('<html>AADSTS50058: silent sign-in failed</html>', { status: 200, headers: { 'content-type': 'text/html' } }),
    () => new Response('{}', { status: 449, headers: { 'content-type': 'application/json', 'x-owa-error': 'Microsoft.Exchange.Clients.Owa2.Server.Core.OwaInvalidCanary403Exception' } }),
    () => json({ Body: { ExceptionName: 'InvalidCanaryException', FaultMessage: 'canary' } }),
    () => json({ Body: { ResponseMessages: { Items: [{ ResponseClass: 'Error', ResponseCode: 'ErrorInvalidCanary' }] } } }),
  ]
  for (const responder of cases) {
    const { client } = mock(responder)
    await assert.rejects(client.findFolders(session), e => {
      assert.ok(e instanceof OwaSessionExpiredError); assert.equal(e.code, 'session-expired')
      assert.match(e.message, /重新复制 cURL/); assert.doesNotMatch(e.message, SECRET)
      assert.equal(e.detectedAt, '2026-12-02T00:00:00.000Z')
      return true
    })
  }
})

test('oversized responses are rejected by Content-Length and while streaming', async () => {
  const declared = new OwaClient({ maxResponseBytes: 1024, fetch: async () => new Response('x', { headers: { 'content-length': '999999', 'content-type': 'application/json' } }) })
  await assert.rejects(declared.findFolders(session), e => e.code === 'too-large')
  const stream = new ReadableStream({ pull(controller) { controller.enqueue(new Uint8Array(512)) } })
  const streamed = new OwaClient({ maxResponseBytes: 2048, fetch: async () => new Response(stream, { headers: { 'content-type': 'application/json' } }) })
  await assert.rejects(streamed.findFolders(session), e => e.code === 'too-large')
})

test('timeouts and caller aborts are distinguished; network errors hide details', async () => {
  const hang = (url, init) => new Promise((_, reject) => init.signal.addEventListener('abort', () => reject(new DOMException('aborted', 'AbortError'))))
  const slow = new OwaClient({ timeoutMs: 30, fetch: hang })
  await assert.rejects(slow.findFolders(session), e => e.code === 'timeout' && /超时/.test(e.message))
  const controller = new AbortController()
  const pending = new OwaClient({ timeoutMs: 5000, fetch: hang }).findFolders(session, controller.signal)
  controller.abort()
  await assert.rejects(pending, e => e.code === 'aborted')
  const broken = new OwaClient({ fetch: async () => { throw Object.assign(new TypeError('fetch failed COOKIE-SYNTHETIC'), { cause: { code: 'ECONNRESET' } }) } })
  await assert.rejects(broken.findFolders(session), e => e.code === 'network' && /ECONNRESET/.test(e.message) && !SECRET.test(e.message))
})

test('credentials are never sent to a tampered host', async () => {
  const { calls, client } = mock(() => json(findItemResponse))
  await assert.rejects(client.findItems({ ...session, url: 'https://outlook.office.com.attacker.test/owa/service.svc' }, { folderId: 'inbox' }))
  assert.equal(calls.length, 0)
})

test('findFolders flattens folders and maps well-known ids', async () => {
  const { calls, client } = mock((url, init) => init.headers.action === 'FindFolder'
    ? json(ok({ RootFolder: { Folders: [
      { __type: 'Folder:#Exchange', FolderId: { Id: 'F-IN', ChangeKey: 'k' }, ParentFolderId: { Id: 'ROOT' }, DisplayName: '收件箱', FolderClass: 'IPF.Note', TotalCount: 10, UnreadCount: 2, ChildFolderCount: 0 },
      { __type: 'Folder:#Exchange', FolderId: { Id: 'F-X' }, DisplayName: 'Projets', TotalCount: 1, UnreadCount: 0 },
    ] } }))
    : json({ Body: { ResponseMessages: { Items: [
      { ResponseClass: 'Success', ResponseCode: 'NoError', Folders: [{ FolderId: { Id: 'F-IN' } }] },
      { ResponseClass: 'Success', ResponseCode: 'NoError', Folders: [{ FolderId: { Id: 'F-SENT' } }] },
      { ResponseClass: 'Error', ResponseCode: 'ErrorFolderNotFound' },
    ] } } }))
  const folders = await client.findFolders(session)
  assert.deepEqual(calls.map(c => c.init.headers.action), ['FindFolder', 'GetFolder'])
  assert.equal(calls[0].body.Body.Traversal, 'Deep')
  assert.deepEqual(folders, [
    { id: 'F-IN', changeKey: 'k', parentId: 'ROOT', name: '收件箱', distinguishedId: 'inbox', folderClass: 'IPF.Note', total: 10, unread: 2, childCount: 0 },
    { id: 'F-X', name: 'Projets', total: 1, unread: 0 },
  ])
})

test('query search uses AQS and falls back to a substring restriction', async () => {
  const { calls, client } = mock((url, init, n) => n === 1
    ? json({ Body: { ResponseMessages: { Items: [{ ResponseClass: 'Error', ResponseCode: 'ErrorInvalidRequest' }] } } })
    : json(findItemResponse))
  const page = await client.findItemsByQuery(session, { folderId: 'inbox', query: 'stage', limit: 5 })
  assert.deepEqual(calls[0].body.Body.QueryString, { __type: 'QueryStringType:#Exchange', Value: 'stage' })
  assert.equal(calls[1].body.Body.QueryString, undefined)
  assert.equal(calls[1].body.Body.Restriction.Item.__type, 'Or:#Exchange')
  assert.equal(page.items[0].itemId, 'AAMk1')
})

test('write operations: UpdateItem, MoveItem, CreateItem and reply', async () => {
  const { calls, client } = mock((url, init) => {
    const action = init.headers.action
    if (action === 'UpdateItem') return json(ok({ Items: [{ ItemId: { Id: 'I1', ChangeKey: 'CK2' } }] }))
    if (action === 'MoveItem') return json(ok({ Items: [{ ItemId: { Id: 'I1-MOVED' } }] }))
    if (action === 'GetItem') return json(ok({ Items: [{ ItemId: { Id: 'ORIG', ChangeKey: 'ORIGCK' }, Subject: 's' }] }))
    return json(ok({ Items: [] }))
  })
  assert.deepEqual(await client.updateItem(session, { itemId: 'I1', isRead: true, flag: false }), { itemId: 'I1', changeKey: 'CK2' })
  const updates = calls[0].body.Body.ItemChanges[0].Updates
  assert.deepEqual(updates[0].Item, { __type: 'Message:#Exchange', IsRead: true })
  assert.equal(updates[1].Item.Flag.FlagStatus, 'NotFlagged')
  assert.deepEqual(await client.moveItem(session, { itemId: 'I1', destinationFolderId: 'deleteditems' }), { itemId: 'I1-MOVED' })
  assert.deepEqual(calls[1].body.Body.ToFolderId.BaseFolderId, { __type: 'DistinguishedFolderId:#Exchange', Id: 'deleteditems' })

  assert.deepEqual(await client.createItem(session, { to: ['Prof <prof@u.fr>'], cc: ['x@y.z'], subject: 'Bonjour', bodyText: 'Salut' }), {})
  const send = calls[2].body.Body
  assert.equal(send.MessageDisposition, 'SendAndSaveCopy')
  assert.equal(send.SavedItemFolderId.BaseFolderId.Id, 'sentitems')
  assert.deepEqual(send.Items[0].ToRecipients, [{ __type: 'EmailAddress:#Exchange', EmailAddress: 'prof@u.fr', RoutingType: 'SMTP', MailboxType: 'OneOff', Name: 'Prof' }])
  assert.deepEqual(send.Items[0].Body, { __type: 'BodyContentType:#Exchange', BodyType: 'Text', Value: 'Salut' })

  await client.createItem(session, { to: [], subject: '', bodyHtml: '<p>ok</p>', mode: 'reply', inReplyTo: 'ORIG', saveCopy: false })
  assert.equal(calls[3].init.headers.action, 'GetItem')
  const reply = calls[4].body.Body
  assert.equal(reply.MessageDisposition, 'SendOnly'); assert.equal(reply.SavedItemFolderId, undefined)
  assert.deepEqual(reply.Items[0].ReferenceItemId, { __type: 'ItemId:#Exchange', Id: 'ORIG', ChangeKey: 'ORIGCK' })
  assert.equal(reply.Items[0].__type, 'ReplyToItem:#Exchange')
  assert.equal(reply.Items[0].NewBodyContent.BodyType, 'HTML')
  assert.throws(() => owaRecipient('not an address'), e => e.code === 'invalid-argument')
})

test('attachments: draft → CreateAttachment → SendItem, and GetAttachment size cap', async () => {
  const { calls, client } = mock((url, init) => {
    const action = init.headers.action
    if (action === 'CreateItem') return json(ok({ Items: [{ ItemId: { Id: 'DRAFT', ChangeKey: 'D1' } }] }))
    if (action === 'CreateAttachment') return json(ok({ Attachments: [{ AttachmentId: { Id: 'A1', RootItemId: 'DRAFT', RootItemChangeKey: 'D2' } }] }))
    if (action === 'GetAttachment') return json(ok({ Attachments: [{ __type: 'FileAttachment:#Exchange', AttachmentId: { Id: 'A1' }, Name: 'n.txt', ContentType: 'text/plain', Content: Buffer.from('hello').toString('base64') }] }))
    return json(ok({}))
  })
  await client.createItem(session, { to: ['a@b.c'], subject: 's', bodyText: 't', attachments: [{ name: 'n.txt', contentType: 'text/plain', bytes: new TextEncoder().encode('hello') }] })
  assert.deepEqual(calls.map(c => c.init.headers.action), ['CreateItem', 'CreateAttachment', 'SendItem'])
  assert.equal(calls[0].body.Body.MessageDisposition, 'SaveOnly')
  assert.equal(calls[1].body.Body.Attachments[0].Content, Buffer.from('hello').toString('base64'))
  assert.deepEqual(calls[2].body.Body.ItemIds, [{ __type: 'ItemId:#Exchange', Id: 'DRAFT', ChangeKey: 'D2' }])
  const content = await client.getAttachment(session, { attachmentId: 'A1' })
  assert.equal(content.content.toString(), 'hello'); assert.equal(content.name, 'n.txt'); assert.equal(content.size, 5)
  await assert.rejects(client.getAttachment(session, { attachmentId: 'A1', maxBytes: 2 }), e => e.code === 'too-large')
  const tiny = new OwaClient({ maxAttachmentBytes: 3, fetch: async () => { throw new Error('must not be called') } })
  await assert.rejects(tiny.createItem(session, { to: ['a@b.c'], subject: 's', attachments: [{ name: 'x', bytes: new Uint8Array(4) }] }), e => e.code === 'too-large')
})

test('owaDate normalizes Exchange date forms', () => {
  assert.equal(owaDate('2026-12-01T09:30:00'), '2026-12-01T09:30:00.000Z')
  assert.equal(owaDate('2026-12-01T09:30:00-05:00'), '2026-12-01T14:30:00.000Z')
  assert.equal(owaDate('/Date(0)/'), '1970-01-01T00:00:00.000Z')
  assert.equal(owaDate('garbage'), undefined)
})
