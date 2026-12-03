/**
 * EWS-over-JSON client that replays the requests Outlook on the web itself sends
 * to `service.svc?action=<Action>`, using a session captured by owa-session.ts.
 *
 * Every result is flattened into plain objects (no `__type` noise) and every
 * error message is built from fixed Chinese text plus server error codes, so
 * cookies and tokens never appear in errors or return values.
 */
import { isAllowedOwaHost, resolveOwaActionUrl, type OwaSessionMaterial } from './owa-session.js'

export type OwaFetch = (input: string, init: RequestInit) => Promise<Response>
export interface OwaClientOptions {
  fetch?: OwaFetch
  now?: () => Date
  /** Per-request timeout including reading the body. Default 30 s. */
  timeoutMs?: number
  /** Response body cap. Default 16 MiB. */
  maxResponseBytes?: number
  /** Raw attachment cap for downloads/uploads. Default 25 MiB. */
  maxAttachmentBytes?: number
  requestServerVersion?: string
}
export interface OwaCallOptions { maxResponseBytes?: number; tolerateItemErrors?: boolean; timeoutMs?: number }

export type OwaErrorCode = 'session-expired' | 'timeout' | 'aborted' | 'network' | 'http' | 'too-large' | 'protocol' | 'exchange' | 'invalid-argument'
export class OwaError extends Error {
  constructor(message: string, readonly code: OwaErrorCode, readonly details: { status?: number; responseCode?: string } = {}) { super(message); this.name = 'OwaError' }
}
/** The pasted browser session no longer works; the user must copy a fresh cURL. */
export class OwaSessionExpiredError extends OwaError {
  declare readonly code: 'session-expired'
  constructor(reason: string, readonly detectedAt?: string, details: { status?: number; responseCode?: string } = {}) {
    super(`Outlook 网页会话已过期或失效（${reason}），请在浏览器重新登录 Outlook 网页后重新复制 cURL 粘贴。`, 'session-expired', details)
    this.name = 'OwaSessionExpiredError'
  }
}

// ---------------------------------------------------------------------------
// Public result shapes

export interface OwaAddress { name?: string; address: string }
export interface OwaFolder {
  id: string; changeKey?: string; parentId?: string; name: string
  distinguishedId?: string; folderClass?: string
  total?: number; unread?: number; childCount?: number
}
export interface OwaItemSummary {
  itemId: string; changeKey?: string; itemClass?: string
  subject: string; from?: OwaAddress; sender?: OwaAddress; displayTo?: string
  received?: string; sent?: string
  isRead: boolean; hasAttachments: boolean; flagged: boolean
  importance?: string; size?: number; folderId?: string; conversationId?: string; preview?: string
}
export interface OwaAttachmentInfo {
  attachmentId: string; name: string; contentType?: string; size?: number
  isInline: boolean; contentId?: string; kind: 'file' | 'item'
}
export interface OwaMessage extends OwaItemSummary {
  to: OwaAddress[]; cc: OwaAddress[]; bcc: OwaAddress[]; replyTo: OwaAddress[]
  internetMessageId?: string; inReplyTo?: string; references?: string
  body?: { type: 'text' | 'html'; value: string }
  attachments: OwaAttachmentInfo[]
}
export interface OwaPage<T> { items: T[]; total?: number; offset: number; more: boolean }
export interface OwaAttachmentContent { attachmentId: string; name: string; contentType: string; size: number; isInline: boolean; contentId?: string; content: Buffer; kind: 'file' | 'item' }
export interface OwaOutgoingAttachment { name: string; contentType?: string; bytes: Uint8Array; contentId?: string; isInline?: boolean }
export interface OwaOutgoing {
  to: string[]; cc?: string[]; bcc?: string[]
  subject: string; bodyText?: string; bodyHtml?: string
  attachments?: OwaOutgoingAttachment[]
  /** Original itemId for reply / reply-all / forward. */
  inReplyTo?: string; inReplyToChangeKey?: string
  mode?: 'new' | 'reply' | 'reply-all' | 'forward'
  /** Default true: SendAndSaveCopy into sentitems. */
  saveCopy?: boolean
}

export const OWA_DISTINGUISHED_FOLDERS = ['inbox', 'sentitems', 'drafts', 'deleteditems', 'junkemail', 'archive', 'msgfolderroot', 'outbox'] as const
/** Exchange JSON data-contract name OWA uses for IndexedPageItemView paging. */
export const OWA_PAGING_TYPE = 'IndexedPageView:#Exchange'

const DEFAULT_TIMEOUT_MS = 30_000
const DEFAULT_MAX_RESPONSE = 16 * 1024 * 1024
const DEFAULT_MAX_ATTACHMENT = 25 * 1024 * 1024
const KEPT_HEADERS = ['cookie', 'x-owa-canary', 'x-anchormailbox', 'authorization', 'x-ms-appname', 'x-clientid', 'prefer'] as const
const EXPIRY_MARKERS = /InvalidCanary|AADSTS\d*|login\.microsoftonline\.com|login\.live\.com|\/owa\/auth\/logon\.aspx|errorfe\.aspx|OwaInvalidCanary/i

const EXCHANGE_MESSAGES: Record<string, string> = {
  ErrorItemNotFound: '邮件不存在，可能已被移动或删除，请刷新列表',
  ErrorFolderNotFound: '文件夹不存在，可能已被重命名或删除',
  ErrorAccessDenied: '没有权限执行该操作',
  ErrorInvalidIdMalformed: '邮件或文件夹 ID 格式不正确',
  ErrorInvalidIdNotAnItemId: 'ID 不是邮件 ID',
  ErrorInvalidIdEmpty: 'ID 为空',
  ErrorChangeKeyRequired: '缺少版本号（ChangeKey），请重新打开邮件后再试',
  ErrorStaleObject: '邮件已被其他客户端修改，请刷新后再试',
  ErrorIrresolvableConflict: '邮件已被其他客户端修改，请刷新后再试',
  ErrorInvalidChangeKey: '邮件版本号已失效，请刷新后再试',
  ErrorQuotaExceeded: '邮箱空间已满',
  ErrorServerBusy: 'Outlook 服务器繁忙（限流），请稍后再试',
  ErrorTooManyObjectsOpened: 'Outlook 服务器繁忙（限流），请稍后再试',
  ErrorExceededConnectionCount: '同时连接过多，请稍后再试',
  ErrorTimeoutExpired: 'Outlook 服务器处理超时，请稍后再试',
  ErrorMessageSizeExceeded: '邮件超过服务器允许的大小',
  ErrorAttachmentSizeLimitExceeded: '附件超过服务器允许的大小',
  ErrorInvalidRecipients: '收件人地址无效',
  ErrorSendAsDenied: '没有以该身份发信的权限',
  ErrorMoveCopyFailed: '移动或复制失败',
  ErrorCannotDeleteObject: '无法删除该项目',
  ErrorMailboxStoreUnavailable: '邮箱存储暂时不可用，请稍后再试',
  ErrorMailboxMoveInProgress: '邮箱正在迁移，请稍后再试',
  ErrorInternalServerError: 'Outlook 服务器内部错误，请稍后再试',
  ErrorInternalServerTransientError: 'Outlook 服务器暂时错误，请稍后再试',
  ErrorInvalidRequest: '请求格式不被服务器接受',
  ErrorSchemaValidation: '请求格式不被服务器接受',
  ErrorInvalidPropertyRequest: '请求了服务器不支持的属性',
  ErrorAttachmentNotFound: '附件不存在',
  ErrorInvalidAttachmentId: '附件 ID 无效',
}
const EXPIRED_CODES = /InvalidCanary|ErrorInvalidCanary|ErrorUnauthorized|ErrorAccessDeniedSession|LogonFailure|ExpiredSession/i

// ---------------------------------------------------------------------------
// Small helpers

type Json = Record<string, any>
const isRecord = (value: unknown): value is Json => value !== null && typeof value === 'object' && !Array.isArray(value)
const asArray = (value: unknown): any[] => Array.isArray(value) ? value : value === undefined || value === null ? [] : [value]
const str = (value: unknown): string | undefined => typeof value === 'string' && value !== '' ? value : undefined
const num = (value: unknown): number | undefined => typeof value === 'number' && Number.isFinite(value) ? value : typeof value === 'string' && /^\d+$/.test(value) ? Number(value) : undefined
const bool = (value: unknown): boolean => value === true || value === 'true' || value === 1

/** Exchange JSON dates: ISO with Z/offset, offset-less (we requested UTC), or WCF `/Date(ms)/`. */
export function owaDate(value: unknown): string | undefined {
  if (typeof value !== 'string' || !value) return undefined
  const wcf = /^\/Date\((-?\d+)(?:[+-]\d{4})?\)\/$/.exec(value)
  const date = wcf ? new Date(Number(wcf[1]))
    : /T\d{2}:\d{2}(:\d{2}(\.\d+)?)?$/.test(value) ? new Date(value + 'Z') : new Date(value)
  return Number.isNaN(date.getTime()) ? undefined : date.toISOString()
}

function address(value: unknown): OwaAddress | undefined {
  const box = isRecord(value) && isRecord(value.Mailbox) ? value.Mailbox : value
  if (!isRecord(box)) return undefined
  const addr = str(box.EmailAddress), name = str(box.Name)
  if (!addr && !name) return undefined
  const result: OwaAddress = { address: addr ?? '' }
  if (name && name !== addr) result.name = name
  return result
}
const addresses = (value: unknown): OwaAddress[] => {
  const list = isRecord(value) && 'Mailbox' in value && Array.isArray(value.Mailbox) ? value.Mailbox : asArray(value)
  return list.map(address).filter((a): a is OwaAddress => a !== undefined)
}

const propertyUri = (field: string) => ({ __type: 'PropertyUri:#Exchange', FieldURI: field })
const constant = (value: string) => ({ __type: 'FieldURIOrConstantType:#Exchange', Item: { __type: 'Constant:#Exchange', Value: value } })
const itemId = (id: string, changeKey?: string) => changeKey ? { __type: 'ItemId:#Exchange', Id: id, ChangeKey: changeKey } : { __type: 'ItemId:#Exchange', Id: id }

/** DistinguishedFolderId for well-known names, FolderId otherwise. */
export function owaFolderRef(folderId: string): Json {
  if (typeof folderId !== 'string' || !folderId) throw new OwaError('缺少文件夹 ID', 'invalid-argument')
  const lower = folderId.toLowerCase()
  return (OWA_DISTINGUISHED_FOLDERS as readonly string[]).includes(lower)
    ? { __type: 'DistinguishedFolderId:#Exchange', Id: lower }
    : { __type: 'FolderId:#Exchange', Id: folderId }
}

/** Parse 'a@b' or 'Name <a@b>' into an Exchange EmailAddress. */
export function owaRecipient(text: string): Json {
  const trimmed = String(text ?? '').trim()
  const match = /^(.*?)\s*<([^<>\s]+@[^<>\s]+)>$/.exec(trimmed)
  const addr = match ? match[2] : trimmed, name = match ? match[1].replace(/^"(.*)"$/, '$1').trim() : ''
  if (!/^[^\s@<>]+@[^\s@<>]+$/.test(addr)) throw new OwaError(`收件人地址格式不正确：${trimmed.slice(0, 200)}`, 'invalid-argument')
  const result: Json = { __type: 'EmailAddress:#Exchange', EmailAddress: addr, RoutingType: 'SMTP', MailboxType: 'OneOff' }
  if (name) result.Name = name
  return result
}

function summary(raw: Json): OwaItemSummary {
  const flag = isRecord(raw.Flag) ? raw.Flag.FlagStatus : undefined
  const item: OwaItemSummary = {
    itemId: str(raw.ItemId?.Id) ?? '',
    subject: typeof raw.Subject === 'string' ? raw.Subject : '',
    isRead: bool(raw.IsRead), hasAttachments: bool(raw.HasAttachments), flagged: flag === 'Flagged',
  }
  const set = <K extends keyof OwaItemSummary>(key: K, value: OwaItemSummary[K] | undefined) => { if (value !== undefined) item[key] = value }
  set('changeKey', str(raw.ItemId?.ChangeKey)); set('itemClass', str(raw.ItemClass))
  set('from', address(raw.From)); set('sender', address(raw.Sender)); set('displayTo', str(raw.DisplayTo))
  set('received', owaDate(raw.DateTimeReceived) ?? owaDate(raw.ReceivedOrRenewTime)); set('sent', owaDate(raw.DateTimeSent))
  set('importance', str(raw.Importance)); set('size', num(raw.Size)); set('folderId', str(raw.ParentFolderId?.Id))
  set('conversationId', str(raw.ConversationId?.Id)); set('preview', str(raw.Preview))
  return item
}

function attachmentInfo(raw: Json): OwaAttachmentInfo {
  const info: OwaAttachmentInfo = {
    attachmentId: str(raw.AttachmentId?.Id) ?? '', name: typeof raw.Name === 'string' ? raw.Name : '',
    isInline: bool(raw.IsInline), kind: String(raw.__type ?? '').startsWith('ItemAttachment') ? 'item' : 'file',
  }
  const contentType = str(raw.ContentType), size = num(raw.Size), contentId = str(raw.ContentId)
  if (contentType) info.contentType = contentType
  if (size !== undefined) info.size = size
  if (contentId) info.contentId = contentId
  return info
}

function message(raw: Json): OwaMessage {
  const result: OwaMessage = {
    ...summary(raw),
    to: addresses(raw.ToRecipients), cc: addresses(raw.CcRecipients), bcc: addresses(raw.BccRecipients), replyTo: addresses(raw.ReplyTo),
    attachments: asArray(raw.Attachments).filter(isRecord).map(attachmentInfo),
  }
  const body = isRecord(raw.Body) ? raw.Body : isRecord(raw.UniqueBody) ? raw.UniqueBody : undefined
  if (body && typeof body.Value === 'string') result.body = { type: String(body.BodyType).toLowerCase() === 'html' ? 'html' : 'text', value: body.Value }
  const internetMessageId = str(raw.InternetMessageId), inReplyTo = str(raw.InReplyTo), references = str(raw.References)
  if (internetMessageId) result.internetMessageId = internetMessageId
  if (inReplyTo) result.inReplyTo = inReplyTo
  if (references) result.references = references
  return result
}

function folder(raw: Json): OwaFolder {
  const result: OwaFolder = { id: str(raw.FolderId?.Id) ?? '', name: typeof raw.DisplayName === 'string' ? raw.DisplayName : '' }
  const set = <K extends keyof OwaFolder>(key: K, value: OwaFolder[K] | undefined) => { if (value !== undefined) result[key] = value }
  set('changeKey', str(raw.FolderId?.ChangeKey)); set('parentId', str(raw.ParentFolderId?.Id))
  set('distinguishedId', str(raw.DistinguishedFolderId)?.toLowerCase()); set('folderClass', str(raw.FolderClass))
  set('total', num(raw.TotalCount)); set('unread', num(raw.UnreadCount)); set('childCount', num(raw.ChildFolderCount))
  return result
}

/** Response messages of a service.svc JSON reply (Body.ResponseMessages.Items, or Body itself). */
export function owaResponseItems(json: unknown): Json[] {
  const body = isRecord(json) && isRecord(json.Body) ? json.Body : isRecord(json) ? json : {}
  if (isRecord(body.ResponseMessages)) return asArray(body.ResponseMessages.Items).filter(isRecord)
  return 'ResponseClass' in body || 'ResponseCode' in body ? [body] : []
}

function checkLimit(bytes: number, max: number, what: string): void {
  if (bytes > max) throw new OwaError(`${what}超过上限 ${Math.floor(max / 1024 / 1024)} MiB`, 'too-large')
}
function decodeBase64(value: unknown, max: number): Buffer {
  if (typeof value !== 'string') return Buffer.alloc(0)
  const clean = value.replace(/\s+/g, '')
  if (!/^[A-Za-z0-9+/]*={0,2}$/.test(clean)) throw new OwaError('附件内容不是有效的 base64', 'protocol')
  checkLimit(Math.floor(clean.length * 3 / 4), max, '附件')
  return Buffer.from(clean, 'base64')
}

// ---------------------------------------------------------------------------

export class OwaClient {
  private readonly fetchImpl: OwaFetch
  private readonly now: () => Date
  private readonly timeoutMs: number
  private readonly maxResponseBytes: number
  private readonly maxAttachmentBytes: number
  private readonly serverVersion: string

  constructor(options: OwaClientOptions = {}) {
    this.fetchImpl = options.fetch ?? ((input, init) => fetch(input, init))
    this.now = options.now ?? (() => new Date())
    this.timeoutMs = options.timeoutMs ?? DEFAULT_TIMEOUT_MS
    this.maxResponseBytes = options.maxResponseBytes ?? DEFAULT_MAX_RESPONSE
    this.maxAttachmentBytes = options.maxAttachmentBytes ?? DEFAULT_MAX_ATTACHMENT
    this.serverVersion = options.requestServerVersion ?? 'Exchange2013'
  }

  /** Build the JSON envelope OWA itself sends. */
  envelope(action: string, body: Json): Json {
    return {
      __type: `${action}JsonRequest:#Exchange`,
      Header: {
        __type: 'JsonRequestHeaders:#Exchange', RequestServerVersion: this.serverVersion,
        TimeZoneContext: { __type: 'TimeZoneContext:#Exchange', TimeZoneDefinition: { __type: 'TimeZoneDefinitionType:#Exchange', Id: 'UTC' } },
      },
      Body: { __type: `${action}Request:#Exchange`, ...body },
    }
  }

  private headers(session: OwaSessionMaterial, extra: Record<string, string>): Record<string, string> {
    const headers: Record<string, string> = {}
    for (const name of KEPT_HEADERS) { const value = session.headers?.[name]; if (value) headers[name] = value }
    if (!headers['x-anchormailbox'] && session.anchorMailbox) headers['x-anchormailbox'] = session.anchorMailbox
    return { ...headers, ...extra }
  }

  /** Fetch with timeout, abort forwarding, manual redirects and a streamed size cap. */
  private async request(url: string, init: RequestInit, signal: AbortSignal | undefined, maxBytes: number, timeoutMs: number): Promise<{ response: Response; bytes: Buffer }> {
    const target = new URL(url)
    if (target.protocol !== 'https:' || !isAllowedOwaHost(target.hostname)) throw new OwaError('会话地址不是 Outlook 网页服务，已拒绝发送凭据', 'invalid-argument')
    if (signal?.aborted) throw new OwaError('请求已取消', 'aborted')
    const controller = new AbortController()
    let timedOut = false
    const timer = setTimeout(() => { timedOut = true; controller.abort() }, timeoutMs)
    const forward = () => controller.abort()
    signal?.addEventListener('abort', forward, { once: true })
    const fail = (error: unknown): never => {
      if (error instanceof OwaError) throw error
      if (timedOut) throw new OwaError(`Outlook 网页请求超时（${Math.round(timeoutMs / 1000)} 秒）`, 'timeout')
      if (signal?.aborted) throw new OwaError('请求已取消', 'aborted')
      const code = (error as { cause?: { code?: string } })?.cause?.code ?? (error as Error)?.name ?? 'unknown'
      throw new OwaError(`无法连接 Outlook 网页服务（${String(code).slice(0, 60)}），请检查网络或代理`, 'network')
    }
    try {
      let response: Response
      try { response = await this.fetchImpl(url, { ...init, redirect: 'manual', signal: controller.signal }) } catch (error) { return fail(error) }
      const declared = Number(response.headers.get('content-length'))
      if (Number.isFinite(declared) && declared > maxBytes) {
        try { await response.body?.cancel() } catch { /* ignore */ }
        checkLimit(declared, maxBytes, 'Outlook 网页响应')
      }
      const chunks: Buffer[] = []
      let total = 0
      try {
        if (response.body) {
          const reader = response.body.getReader()
          for (;;) {
            const { done, value } = await reader.read()
            if (done) break
            total += value.byteLength
            if (total > maxBytes) { try { await reader.cancel() } catch { /* ignore */ } checkLimit(total, maxBytes, 'Outlook 网页响应') }
            chunks.push(Buffer.from(value))
          }
        }
      } catch (error) { return fail(error) }
      return { response, bytes: Buffer.concat(chunks, total) }
    } finally {
      clearTimeout(timer)
      signal?.removeEventListener('abort', forward)
    }
  }

  private expired(reason: string, details: { status?: number; responseCode?: string } = {}): OwaSessionExpiredError {
    return new OwaSessionExpiredError(reason, this.now().toISOString(), details)
  }

  /** Detect login redirects / canary failures in any HTTP response. */
  private checkHttp(response: Response, text: string): void {
    const status = response.status
    const owaError = response.headers.get('x-owa-error') ?? ''
    if (status === 401 || status === 403 || status === 440) throw this.expired(`HTTP ${status}`, { status })
    if (status >= 300 && status < 400) throw this.expired('被重定向到登录页', { status })
    if (/InvalidCanary/i.test(owaError)) throw this.expired('X-OWA-CANARY 无效', { status })
    const contentType = response.headers.get('content-type') ?? ''
    if (!/json/i.test(contentType) || status >= 400) {
      if (EXPIRY_MARKERS.test(text.slice(0, 64 * 1024)) || EXPIRY_MARKERS.test(owaError)) throw this.expired(/InvalidCanary/i.test(text) ? 'X-OWA-CANARY 无效' : '服务器要求重新登录', { status })
    }
    if (status < 200 || status >= 300) {
      const errorName = /^[\w.]{1,120}$/.test(owaError) ? `，${owaError.split('.').pop()}` : ''
      throw new OwaError(`Outlook 网页返回 HTTP ${status}${errorName}`, 'http', { status })
    }
  }

  private checkItems(json: unknown, action: string, tolerate: boolean): void {
    const body = isRecord(json) && isRecord(json.Body) ? json.Body : undefined
    // Top-level fault (e.g. {"Body":{"ExceptionName":..., "FaultMessage":..., "ResponseCode":...}}).
    if (body && (body.ExceptionName || body.FaultMessage) && !body.ResponseMessages) {
      const code = str(body.ResponseCode) ?? str(body.ErrorCode) ?? str(body.ExceptionName) ?? 'Unknown'
      if (EXPIRED_CODES.test(code) || EXPIRED_CODES.test(String(body.ExceptionName ?? ''))) throw this.expired('X-OWA-CANARY 无效', { responseCode: code })
      throw this.exchangeError(action, code, str(body.FaultMessage) ?? str(body.MessageText))
    }
    for (const item of owaResponseItems(json)) {
      const code = str(item.ResponseCode)
      if ((item.ResponseClass === 'Error' || (code && code !== 'NoError')) && item.ResponseClass !== 'Warning') {
        if (code && EXPIRED_CODES.test(code)) throw this.expired('X-OWA-CANARY 无效', { responseCode: code })
        if (!tolerate) throw this.exchangeError(action, code ?? 'Unknown', str(item.MessageText))
      }
    }
  }

  private exchangeError(action: string, code: string, messageText?: string): OwaError {
    const known = EXCHANGE_MESSAGES[code]
    const detail = messageText ? `：${messageText.replace(/[\r\n]+/g, ' ').slice(0, 200)}` : ''
    return new OwaError(`Outlook 网页 ${action} 失败（${code}）${known ? '，' + known : detail}`, 'exchange', { responseCode: code })
  }

  /** POST one EWS-over-JSON action. Throws OwaSessionExpiredError / OwaError; returns the parsed JSON root. */
  async call(session: OwaSessionMaterial, action: string, body: Json, signal?: AbortSignal, options: OwaCallOptions = {}): Promise<Json> {
    if (!/^[A-Za-z][A-Za-z0-9]{0,63}$/.test(action)) throw new OwaError('无效的 Outlook 网页操作名', 'invalid-argument')
    const url = new URL(resolveOwaActionUrl(session))
    url.searchParams.set('action', action)
    if (!url.searchParams.has('app')) url.searchParams.set('app', 'Mail')
    const { response, bytes } = await this.request(url.toString(), {
      method: 'POST',
      headers: this.headers(session, { 'content-type': 'application/json; charset=utf-8', action, accept: 'application/json' }),
      body: JSON.stringify(this.envelope(action, body)),
    }, signal, options.maxResponseBytes ?? this.maxResponseBytes, options.timeoutMs ?? this.timeoutMs)
    const text = bytes.toString('utf8')
    this.checkHttp(response, text)
    let json: unknown
    try { json = JSON.parse(text.replace(/^\uFEFF/, '')) } catch {
      if (EXPIRY_MARKERS.test(text.slice(0, 64 * 1024))) throw this.expired('服务器要求重新登录', { status: response.status })
      throw new OwaError(`Outlook 网页 ${action} 返回的不是 JSON`, 'protocol', { status: response.status })
    }
    if (!isRecord(json)) throw new OwaError(`Outlook 网页 ${action} 返回格式不正确`, 'protocol')
    this.checkItems(json, action, options.tolerateItemErrors === true)
    return json
  }

  private first(json: Json, action: string): Json {
    const item = owaResponseItems(json)[0]
    if (!item) throw new OwaError(`Outlook 网页 ${action} 返回为空`, 'protocol')
    return item
  }

  // ------------------------------------------------------------------ reads

  /** All mail folders below msgfolderroot (deep), with well-known names resolved when possible. */
  async findFolders(session: OwaSessionMaterial, signal?: AbortSignal): Promise<OwaFolder[]> {
    const json = await this.call(session, 'FindFolder', {
      FolderShape: { __type: 'FolderResponseShape:#Exchange', BaseShape: 'AllProperties' },
      ParentFolderIds: [owaFolderRef('msgfolderroot')],
      Traversal: 'Deep',
      Paging: { __type: OWA_PAGING_TYPE, BasePoint: 'Beginning', Offset: 0, MaxEntriesReturned: 1000 },
      ReturnParentFolder: true,
    }, signal)
    const root = this.first(json, 'FindFolder').RootFolder
    const folders = asArray(root?.Folders).filter(isRecord).map(folder).filter(f => f.id)
    const known = OWA_DISTINGUISHED_FOLDERS.filter(name => name !== 'msgfolderroot' && name !== 'outbox')
    try {
      const ids = await this.call(session, 'GetFolder', {
        FolderShape: { __type: 'FolderResponseShape:#Exchange', BaseShape: 'IdOnly' },
        FolderIds: known.map(owaFolderRef),
      }, signal, { tolerateItemErrors: true })
      owaResponseItems(ids).forEach((item, index) => {
        const id = str(asArray(item.Folders)[0]?.FolderId?.Id)
        const match = id ? folders.find(f => f.id === id) : undefined
        if (match && !match.distinguishedId && known[index]) match.distinguishedId = known[index]
      })
    } catch (error) {
      if (error instanceof OwaSessionExpiredError) throw error
      // Well-known name mapping is best effort; the folder list itself succeeded.
    }
    return folders
  }

  private restriction(options: { unreadOnly?: boolean; since?: Date | string; until?: Date | string }): Json | undefined {
    const parts: Json[] = []
    const instant = (value: Date | string, name: string) => {
      const date = value instanceof Date ? value : new Date(value)
      if (Number.isNaN(date.getTime())) throw new OwaError(`${name} 不是有效时间`, 'invalid-argument')
      return date.toISOString()
    }
    if (options.unreadOnly) parts.push({ __type: 'IsEqualTo:#Exchange', Item: propertyUri('IsRead'), FieldURIOrConstant: constant('false') })
    if (options.since !== undefined) parts.push({ __type: 'IsGreaterThanOrEqualTo:#Exchange', Item: propertyUri('DateTimeReceived'), FieldURIOrConstant: constant(instant(options.since, 'since')) })
    if (options.until !== undefined) parts.push({ __type: 'IsLessThanOrEqualTo:#Exchange', Item: propertyUri('DateTimeReceived'), FieldURIOrConstant: constant(instant(options.until, 'until')) })
    if (!parts.length) return undefined
    return { __type: 'RestrictionType:#Exchange', Item: parts.length === 1 ? parts[0] : { __type: 'And:#Exchange', Items: parts } }
  }

  private findBody(folderId: string, limit = 20, offset = 0): Json {
    if (!Number.isSafeInteger(limit) || limit < 1 || limit > 1000) throw new OwaError('limit 必须是 1–1000 的整数', 'invalid-argument')
    if (!Number.isSafeInteger(offset) || offset < 0) throw new OwaError('offset 必须是非负整数', 'invalid-argument')
    return {
      ItemShape: {
        __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly',
        AdditionalProperties: ['ItemClass', 'Subject', 'From', 'Sender', 'DisplayTo', 'DateTimeReceived', 'DateTimeSent', 'IsRead', 'HasAttachments', 'Flag', 'Importance', 'Size', 'ParentFolderId', 'ConversationId'].map(propertyUri),
      },
      ParentFolderIds: [owaFolderRef(folderId)],
      Traversal: 'Shallow',
      Paging: { __type: OWA_PAGING_TYPE, BasePoint: 'Beginning', Offset: offset, MaxEntriesReturned: limit },
      SortOrder: [{ __type: 'SortResults:#Exchange', Order: 'Descending', Path: propertyUri('DateTimeReceived') }],
    }
  }

  private page(json: Json, offset: number): OwaPage<OwaItemSummary> {
    const root = this.first(json, 'FindItem').RootFolder ?? {}
    const items = asArray(root.Items).filter(isRecord).map(summary).filter(item => item.itemId)
    const total = num(root.TotalItemsInView)
    const more = root.IncludesLastItemInRange === undefined ? (total !== undefined ? offset + items.length < total : false) : !bool(root.IncludesLastItemInRange)
    return total === undefined ? { items, offset, more } : { items, total, offset, more }
  }

  /** Newest first. `since`/`until` are inclusive instants on DateTimeReceived. */
  async findItems(session: OwaSessionMaterial, options: { folderId: string; limit?: number; offset?: number; unreadOnly?: boolean; since?: Date | string; until?: Date | string }, signal?: AbortSignal): Promise<OwaPage<OwaItemSummary>> {
    const body = this.findBody(options.folderId, options.limit, options.offset)
    const restriction = this.restriction(options)
    if (restriction) body.Restriction = restriction
    return this.page(await this.call(session, 'FindItem', body, signal), options.offset ?? 0)
  }

  /** AQS search (subject, body, sender ...). Falls back to Subject/Body substring restriction if AQS is rejected. */
  async findItemsByQuery(session: OwaSessionMaterial, options: { folderId: string; query: string; limit?: number; offset?: number }, signal?: AbortSignal): Promise<OwaPage<OwaItemSummary>> {
    const query = String(options.query ?? '').trim()
    if (!query || query.length > 1000) throw new OwaError('搜索词不能为空且最多 1000 个字符', 'invalid-argument')
    const body = this.findBody(options.folderId, options.limit, options.offset)
    try {
      return this.page(await this.call(session, 'FindItem', { ...body, QueryString: { __type: 'QueryStringType:#Exchange', Value: query } }, signal), options.offset ?? 0)
    } catch (error) {
      if (!(error instanceof OwaError) || error.code !== 'exchange' || !/ErrorInvalidRequest|ErrorSchemaValidation|ErrorInvalidPropertyRequest|ErrorUnsupportedQueryFilter|ErrorQueryFilterTooLong/.test(error.details.responseCode ?? '')) throw error
    }
    const contains = (field: string) => ({ __type: 'Contains:#Exchange', Item: propertyUri(field), Constant: { __type: 'Constant:#Exchange', Value: query }, ContainmentMode: 'Substring', ContainmentComparison: 'IgnoreCase' })
    body.Restriction = { __type: 'RestrictionType:#Exchange', Item: { __type: 'Or:#Exchange', Items: [contains('Subject'), contains('Body')] } }
    return this.page(await this.call(session, 'FindItem', body, signal), options.offset ?? 0)
  }

  /** One message with recipients, body (Text by default) and attachment metadata. */
  async getItem(session: OwaSessionMaterial, options: { itemId: string; bodyType?: 'Text' | 'HTML' | 'Best' }, signal?: AbortSignal): Promise<OwaMessage> {
    if (!options?.itemId) throw new OwaError('缺少邮件 ID', 'invalid-argument')
    const json = await this.call(session, 'GetItem', {
      ItemShape: {
        __type: 'ItemResponseShape:#Exchange', BaseShape: 'AllProperties', BodyType: options.bodyType ?? 'Text',
        AdditionalProperties: ['InternetMessageId', 'InReplyTo', 'References', 'ReplyTo', 'BccRecipients'].map(propertyUri),
      },
      ItemIds: [itemId(options.itemId)],
    }, signal)
    const raw = asArray(this.first(json, 'GetItem').Items)[0]
    if (!isRecord(raw)) throw new OwaError('Outlook 网页 GetItem 没有返回邮件', 'protocol')
    return message(raw)
  }

  /** Raw RFC 822 bytes of a message (MimeContent), for reuse with a MIME parser. */
  async getItemMime(session: OwaSessionMaterial, options: { itemId: string; maxBytes?: number }, signal?: AbortSignal): Promise<Buffer> {
    const max = options.maxBytes ?? this.maxAttachmentBytes
    const json = await this.call(session, 'GetItem', {
      ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly', IncludeMimeContent: true },
      ItemIds: [itemId(options.itemId)],
    }, signal, { maxResponseBytes: Math.ceil(max * 4 / 3) + 64 * 1024 })
    const raw = asArray(this.first(json, 'GetItem').Items)[0]
    const mime = isRecord(raw) ? raw.MimeContent : undefined
    return decodeBase64(isRecord(mime) ? mime.Value : mime, max)
  }

  // ----------------------------------------------------------------- writes

  async updateItem(session: OwaSessionMaterial, options: { itemId: string; changeKey?: string; isRead?: boolean; flag?: boolean }, signal?: AbortSignal): Promise<{ itemId: string; changeKey?: string }> {
    const updates: Json[] = []
    if (options.isRead !== undefined) updates.push({ __type: 'SetItemField:#Exchange', Path: propertyUri('IsRead'), Item: { __type: 'Message:#Exchange', IsRead: options.isRead } })
    if (options.flag !== undefined) updates.push({ __type: 'SetItemField:#Exchange', Path: propertyUri('Flag'), Item: { __type: 'Message:#Exchange', Flag: { __type: 'FlagType:#Exchange', FlagStatus: options.flag ? 'Flagged' : 'NotFlagged' } } })
    if (!updates.length) throw new OwaError('没有要修改的字段', 'invalid-argument')
    const json = await this.call(session, 'UpdateItem', {
      ItemChanges: [{ __type: 'ItemChange:#Exchange', ItemId: itemId(options.itemId, options.changeKey), Updates: updates }],
      ConflictResolution: 'AlwaysOverwrite', MessageDisposition: 'SaveOnly', SuppressReadReceipts: true,
    }, signal)
    const id = asArray(this.first(json, 'UpdateItem').Items)[0]?.ItemId
    return { itemId: str(id?.Id) ?? options.itemId, ...(str(id?.ChangeKey) ? { changeKey: id.ChangeKey } : {}) }
  }

  /** Returns the new itemId when Exchange reports one (ids change on move). */
  async moveItem(session: OwaSessionMaterial, options: { itemId: string; destinationFolderId: string }, signal?: AbortSignal): Promise<{ itemId?: string; changeKey?: string }> {
    const json = await this.call(session, 'MoveItem', {
      ToFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: owaFolderRef(options.destinationFolderId) },
      ItemIds: [itemId(options.itemId)], ReturnNewItemIds: true,
    }, signal)
    const id = asArray(this.first(json, 'MoveItem').Items)[0]?.ItemId
    const result: { itemId?: string; changeKey?: string } = {}
    if (str(id?.Id)) result.itemId = id.Id
    if (str(id?.ChangeKey)) result.changeKey = id.ChangeKey
    return result
  }

  async deleteItem(session: OwaSessionMaterial, options: { itemId: string; mode?: 'MoveToDeletedItems' | 'SoftDelete' | 'HardDelete' }, signal?: AbortSignal): Promise<void> {
    await this.call(session, 'DeleteItem', { ItemIds: [itemId(options.itemId)], DeleteType: options.mode ?? 'MoveToDeletedItems', SuppressReadReceipts: true }, signal)
  }

  private attachmentsPayload(list: OwaOutgoingAttachment[]): Json[] {
    let total = 0
    return list.map(attachment => {
      if (!attachment || typeof attachment.name !== 'string' || !(attachment.bytes instanceof Uint8Array)) throw new OwaError('附件必须包含文件名与二进制内容', 'invalid-argument')
      total += attachment.bytes.byteLength
      checkLimit(total, this.maxAttachmentBytes, '附件总大小')
      const payload: Json = { __type: 'FileAttachment:#Exchange', Name: attachment.name, ContentType: attachment.contentType || 'application/octet-stream', Content: Buffer.from(attachment.bytes).toString('base64'), IsInline: attachment.isInline === true }
      if (attachment.contentId) payload.ContentId = attachment.contentId
      return payload
    })
  }

  /** Attach files to a draft; returns the draft's new ChangeKey (required by SendItem). */
  async createAttachment(session: OwaSessionMaterial, options: { parentItemId: string; parentChangeKey?: string; attachments: OwaOutgoingAttachment[] }, signal?: AbortSignal): Promise<{ attachmentIds: string[]; itemId: string; changeKey?: string }> {
    const payload = this.attachmentsPayload(options.attachments ?? [])
    if (!payload.length) throw new OwaError('没有要上传的附件', 'invalid-argument')
    const json = await this.call(session, 'CreateAttachment', { ParentItemId: itemId(options.parentItemId, options.parentChangeKey), Attachments: payload }, signal)
    const created = owaResponseItems(json).flatMap(item => asArray(item.Attachments)).filter(isRecord)
    const last = created.at(-1)?.AttachmentId
    const result: { attachmentIds: string[]; itemId: string; changeKey?: string } = {
      attachmentIds: created.map(a => str(a.AttachmentId?.Id)).filter((id): id is string => id !== undefined),
      itemId: str(last?.RootItemId) ?? options.parentItemId,
    }
    if (str(last?.RootItemChangeKey)) result.changeKey = last.RootItemChangeKey
    return result
  }

  /** Download one attachment through GetAttachment (base64 in JSON); ItemAttachments come back as RFC 822. */
  async getAttachment(session: OwaSessionMaterial, options: { attachmentId: string; maxBytes?: number }, signal?: AbortSignal): Promise<OwaAttachmentContent> {
    const max = options.maxBytes ?? this.maxAttachmentBytes
    const json = await this.call(session, 'GetAttachment', {
      AttachmentShape: { __type: 'AttachmentResponseShape:#Exchange', IncludeMimeContent: true },
      AttachmentIds: [{ __type: 'AttachmentId:#Exchange', Id: options.attachmentId }],
    }, signal, { maxResponseBytes: Math.ceil(max * 4 / 3) + 256 * 1024 })
    const raw = asArray(this.first(json, 'GetAttachment').Attachments)[0]
    if (!isRecord(raw)) throw new OwaError('Outlook 网页 GetAttachment 没有返回附件', 'protocol')
    const info = attachmentInfo(raw)
    const content = info.kind === 'item' ? decodeBase64(raw.Item?.MimeContent?.Value, max) : decodeBase64(raw.Content, max)
    const result: OwaAttachmentContent = {
      attachmentId: info.attachmentId || options.attachmentId, name: info.name || (info.kind === 'item' ? 'attached-message.eml' : 'attachment'),
      contentType: info.kind === 'item' ? 'message/rfc822' : info.contentType ?? 'application/octet-stream',
      size: content.byteLength, isInline: info.isInline, content, kind: info.kind,
    }
    if (info.contentId) result.contentId = info.contentId
    return result
  }

  /** Streamed raw download via OWA's `service.svc/s/GetFileAttachment` (no base64 overhead). */
  async downloadAttachment(session: OwaSessionMaterial, options: { attachmentId: string; maxBytes?: number }, signal?: AbortSignal): Promise<{ content: Buffer; contentType: string; filename?: string }> {
    const canary = session.headers?.['x-owa-canary']
    if (!canary) throw new OwaError('会话缺少 X-OWA-CANARY，无法直接下载附件', 'invalid-argument')
    const url = new URL(resolveOwaActionUrl(session))
    url.pathname = url.pathname + '/s/GetFileAttachment'
    url.search = ''
    url.searchParams.set('id', options.attachmentId)
    url.searchParams.set('X-OWA-CANARY', canary)
    const { response, bytes } = await this.request(url.toString(), { method: 'GET', headers: this.headers(session, {}) }, signal, options.maxBytes ?? this.maxAttachmentBytes, this.timeoutMs)
    this.checkHttp(response, /json|html|text/i.test(response.headers.get('content-type') ?? '') ? bytes.subarray(0, 64 * 1024).toString('utf8') : '')
    const disposition = response.headers.get('content-disposition') ?? ''
    const star = /filename\*=(?:UTF-8'')?([^;]+)/i.exec(disposition), plain = /filename="?([^";]+)"?/i.exec(disposition)
    let filename: string | undefined
    try { filename = star ? decodeURIComponent(star[1].trim().replace(/^"|"$/g, '')) : plain?.[1] } catch { filename = plain?.[1] }
    const result: { content: Buffer; contentType: string; filename?: string } = { content: bytes, contentType: response.headers.get('content-type') ?? 'application/octet-stream' }
    if (filename) result.filename = filename
    return result
  }

  private messageFields(outgoing: OwaOutgoing): Json {
    const fields: Json = {}
    const list = (values: string[] | undefined) => (values ?? []).filter(v => String(v).trim()).map(owaRecipient)
    const to = list(outgoing.to), cc = list(outgoing.cc), bcc = list(outgoing.bcc)
    if (to.length) fields.ToRecipients = to
    if (cc.length) fields.CcRecipients = cc
    if (bcc.length) fields.BccRecipients = bcc
    return fields
  }

  private bodyContent(outgoing: OwaOutgoing): Json {
    return outgoing.bodyHtml !== undefined && outgoing.bodyHtml !== ''
      ? { __type: 'BodyContentType:#Exchange', BodyType: 'HTML', Value: outgoing.bodyHtml }
      : { __type: 'BodyContentType:#Exchange', BodyType: 'Text', Value: outgoing.bodyText ?? '' }
  }

  /**
   * Send a new message, reply, reply-all or forward. With attachments the
   * message is saved as a draft first, files are added, then SendItem is used.
   */
  async createItem(session: OwaSessionMaterial, outgoing: OwaOutgoing, signal?: AbortSignal): Promise<{ itemId?: string; changeKey?: string }> {
    const mode = outgoing.mode ?? 'new'
    const saveCopy = outgoing.saveCopy !== false
    const attachments = outgoing.attachments ?? []
    if (attachments.length) this.attachmentsPayload(attachments) // validate sizes before any server change
    const recipients = this.messageFields(outgoing)
    if (mode !== 'reply' && mode !== 'reply-all' && !recipients.ToRecipients && !recipients.CcRecipients && !recipients.BccRecipients) throw new OwaError('至少需要一个收件人', 'invalid-argument')
    let item: Json
    if (mode === 'new') {
      item = { __type: 'Message:#Exchange', Subject: outgoing.subject ?? '', Body: this.bodyContent(outgoing), ...recipients }
    } else {
      if (!outgoing.inReplyTo) throw new OwaError('回复或转发需要原邮件 ID（inReplyTo）', 'invalid-argument')
      let changeKey = outgoing.inReplyToChangeKey
      if (!changeKey) changeKey = (await this.getItem(session, { itemId: outgoing.inReplyTo }, signal)).changeKey
      const type = mode === 'reply' ? 'ReplyToItem' : mode === 'reply-all' ? 'ReplyAllToItem' : 'ForwardItem'
      item = { __type: `${type}:#Exchange`, ReferenceItemId: itemId(outgoing.inReplyTo, changeKey), NewBodyContent: this.bodyContent(outgoing), ...recipients }
      if (outgoing.subject) item.Subject = outgoing.subject
    }
    const sentItems = { __type: 'TargetFolderId:#Exchange', BaseFolderId: owaFolderRef('sentitems') }
    if (!attachments.length) {
      const body: Json = { Items: [item], MessageDisposition: saveCopy ? 'SendAndSaveCopy' : 'SendOnly' }
      if (saveCopy) body.SavedItemFolderId = sentItems
      const json = await this.call(session, 'CreateItem', body, signal)
      const id = asArray(this.first(json, 'CreateItem').Items)[0]?.ItemId
      return str(id?.Id) ? { itemId: id.Id, ...(str(id.ChangeKey) ? { changeKey: id.ChangeKey } : {}) } : {}
    }
    const draftJson = await this.call(session, 'CreateItem', { Items: [item], MessageDisposition: 'SaveOnly', SavedItemFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: owaFolderRef('drafts') } }, signal)
    const draftId = asArray(this.first(draftJson, 'CreateItem').Items)[0]?.ItemId
    if (!str(draftId?.Id)) throw new OwaError('Outlook 网页没有返回草稿 ID，无法添加附件', 'protocol')
    const attached = await this.createAttachment(session, { parentItemId: draftId.Id, parentChangeKey: str(draftId.ChangeKey), attachments }, signal)
    await this.sendItem(session, { itemId: attached.itemId, changeKey: attached.changeKey ?? str(draftId.ChangeKey), saveCopy }, signal)
    return {}
  }

  async sendItem(session: OwaSessionMaterial, options: { itemId: string; changeKey?: string; saveCopy?: boolean }, signal?: AbortSignal): Promise<void> {
    const saveCopy = options.saveCopy !== false
    const body: Json = { ItemIds: [itemId(options.itemId, options.changeKey)], SaveItemToFolder: saveCopy }
    if (saveCopy) body.SavedItemFolderId = { __type: 'TargetFolderId:#Exchange', BaseFolderId: owaFolderRef('sentitems') }
    await this.call(session, 'SendItem', body, signal)
  }
}
