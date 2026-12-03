import { randomUUID } from 'node:crypto'
import { open as openFile, mkdir, open, unlink } from 'node:fs/promises'
import { constants } from 'node:fs'
import { basename, join } from 'node:path'
import addressParser from 'nodemailer/lib/addressparser/index.js'
import { OwaClient, OwaSessionExpiredError, type OwaFolder, type OwaItemSummary, type OwaMessage, type OwaOutgoing } from './owa-client.js'
import { markOwaSessionExpired, owaSessionStatus, readOwaSession, type OwaSessionMaterial } from './owa-session.js'
import { OWA_ATTACHMENT_BYTES, type ResolvedEmailConfig, type ResolvedEmailSettings } from './config.js'
import { buildReplyMessage, replyCc, validateAttachmentPaths } from './mail-client.js'
import { flattenAddresses, sanitizeFilename, stripHtml, truncateText } from './parse.js'
import { richEmailBody } from './rich-body.js'
import { prepareMailBody } from './outgoing-body.js'
import { assertRecipientsAllowed, normalizeRecipients } from './recipient-policy.js'
import { redactCredentials } from './credential-redaction.js'
import type { ReplyOptions } from './reply-locale.js'
import type {
  AddressEntry,
  EmailAttachmentMeta,
  EmailAttachmentResult,
  EmailFolderRow,
  EmailFoldersResult,
  EmailListResult,
  EmailMarkAction,
  EmailMarkResult,
  EmailReadResult,
  EmailReplyMode,
  EmailReplyResult,
  EmailSearchResult,
  EmailSendResult,
  EmailWatchResult,
  ListedMessage,
} from './types.js'

type MessageRef = number | string

/**
 * The slice of OwaClient this service uses. Declared structurally so tests and
 * embedders can hand in a fake; the real client must stay assignable to it.
 */
export type OwaClientLike = Pick<OwaClient,
  'findFolders' | 'findItems' | 'findItemsByQuery' | 'getItem' | 'updateItem' | 'moveItem' | 'createItem' | 'getAttachment'>

export interface OwaMailDependencies {
  client?: OwaClientLike
  /** Session lookup; defaults to the on-disk session store. */
  session?: (account: string) => OwaSessionMaterial | undefined
  /** Called when the server rejected a session; defaults to flagging the stored session. */
  expired?: (account: string) => void
  fetch?: typeof fetch
}

/** What the user has to do when an account has no usable session yet. */
export const OWA_CONNECT_HINT = '在浏览器登录 Outlook 网页 → 打开开发者工具「网络」面板 → 右键一条 service.svc?action=… 请求「复制为 cURL」→ 粘贴到「设置 → 邮件」该账号卡片的「连接 Outlook 网页」'

/** Card/health view of one account's stored session; never exposes its contents. */
export function owaConnection(account: string): { connected: boolean; capturedAt?: string; possiblyExpired: boolean } {
  try {
    const status = owaSessionStatus(account)
    const connected = status.exists && status.valid
    return { connected, ...(connected && status.capturedAt ? { capturedAt: status.capturedAt } : {}), possiblyExpired: connected && status.possiblyExpired }
  } catch {
    return { connected: false, possiblyExpired: false }
  }
}

/** Distinguished Exchange folders and the IMAP-style paths tools already use. */
const DISTINGUISHED: Record<string, { path: string; specialUse: string }> = {
  inbox: { path: 'INBOX', specialUse: '\\Inbox' },
  sentitems: { path: 'Sent', specialUse: '\\Sent' },
  drafts: { path: 'Drafts', specialUse: '\\Drafts' },
  deleteditems: { path: 'Trash', specialUse: '\\Trash' },
  junkemail: { path: 'Junk', specialUse: '\\Junk' },
  archive: { path: 'Archive', specialUse: '\\Archive' },
}
const FOLDER_TTL_MS = 60_000

interface FolderEntry { id: string; path: string; name: string; specialUse: string; parentPath: string; unread?: number; total?: number; distinguished?: string }

function notConnected(name: string): Error {
  const error = new Error('账号 "' + name + '" 的 Outlook 网页通道尚未连接：' + OWA_CONNECT_HINT)
  ;(error as any).code = 'owa-not-connected'
  return error
}

function sessionExpired(name: string): Error {
  const error = new Error('账号 "' + name + '" 的 Outlook 网页会话已失效（登录过期或已注销）：请重新' + OWA_CONNECT_HINT)
  ;(error as any).code = 'session-expired'
  return error
}

/** Accept the address shapes an OWA payload may carry: text, {name,address} or a list of either. */
function addresses(value: unknown): AddressEntry[] {
  if (value === undefined || value === null || value === '') return []
  if (Array.isArray(value)) return value.flatMap(addresses)
  if (typeof value === 'string') return flattenAddresses(addressParser(value, { flatten: true }))
  if (typeof value === 'object') {
    const row = value as Record<string, unknown>
    const address = typeof row.address === 'string' ? row.address : typeof row.email === 'string' ? row.email : typeof row.EmailAddress === 'string' ? row.EmailAddress : undefined
    const name = typeof row.name === 'string' ? row.name : typeof row.Name === 'string' ? row.Name : undefined
    return flattenAddresses([{ name, address }])
  }
  return []
}

function dateText(value: unknown): string {
  if (typeof value !== 'string' || value === '') return ''
  const ms = Date.parse(value)
  return Number.isNaN(ms) ? value : new Date(ms).toISOString()
}

const dateOf = (m: OwaItemSummary) => dateText(m.received ?? m.sent)

function listRow(m: OwaItemSummary): ListedMessage {
  return {
    uid: String(m.itemId),
    date: dateOf(m),
    from: addresses(m.from ?? m.sender),
    subject: m.subject ?? '',
    seen: m.isRead === true,
    flagged: m.flagged === true,
    size: Number.isFinite(Number(m.size)) && Number(m.size) >= 0 ? Number(m.size) : 0,
    hasAttachments: m.hasAttachments === true,
  }
}

/**
 * Outlook-web transport: every operation is one service.svc call made with the
 * session the user captured from their own browser. Item ids are opaque
 * strings and stay unchanged from list to read/mark/reply, like AgentMail ids.
 */
export class OwaMailService {
  private client: OwaClientLike
  private lookup: (account: string) => OwaSessionMaterial | undefined
  private expired: (account: string) => void
  private folderCache = new Map<string, { at: number; rows: FolderEntry[] }>()
  private watches = new Map<string, Set<string>>()
  private watchGeneration = 0
  constructor(private settings: ResolvedEmailSettings, dependencies: OwaMailDependencies = {}) {
    this.client = dependencies.client ?? new OwaClient(dependencies.fetch ? { fetch: dependencies.fetch } : {})
    this.lookup = dependencies.session ?? readOwaSession
    this.expired = dependencies.expired ?? (dependencies.session ? () => {} : markOwaSessionExpired)
  }
  private account(name: string): ResolvedEmailConfig {
    const cfg = this.settings.accounts.get(name)
    if (cfg?.transport !== 'owa') throw new Error('Outlook 网页账号不存在')
    return cfg
  }
  private session(name: string): OwaSessionMaterial {
    this.account(name)
    let material: OwaSessionMaterial | undefined
    try {
      material = this.lookup(name)
    } catch (error) {
      throw new Error('账号 "' + name + '" 的 Outlook 网页会话无法读取（' + redactCredentials(error instanceof Error ? error.message : String(error)) + '）：请重新' + OWA_CONNECT_HINT)
    }
    if (!material) throw notConnected(name)
    return material
  }
  /** Run one client call; translate an expired session and keep credentials out of messages. */
  private async call<T>(name: string, signal: AbortSignal | undefined, run: (session: OwaSessionMaterial) => Promise<T>): Promise<T> {
    signal?.throwIfAborted()
    const session = this.session(name)
    try {
      const value = await run(session)
      signal?.throwIfAborted()
      return value
    } catch (error) {
      signal?.throwIfAborted()
      if (error instanceof OwaSessionExpiredError || (error as any)?.code === 'session-expired') {
        this.folderCache.delete(name)
        try { this.expired(name) } catch { /* the flag is advisory */ }
        throw sessionExpired(name)
      }
      if (error instanceof Error) {
        let message = redactCredentials(error.message)
        for (const value of Object.values(session.headers ?? {})) {
          if (typeof value === 'string' && value.length >= 8) message = message.split(value).join('[redacted]')
        }
        if (message !== error.message) {
          const safe = new Error(message)
          if ((error as any).code !== undefined) (safe as any).code = (error as any).code
          throw safe
        }
      }
      throw error
    }
  }
  private id(uid: MessageRef): string {
    if (typeof uid !== 'string' || !uid || uid.length > 998 || /[\x00-\x1f\x7f]/.test(uid))
      throw new Error('Outlook 网页 uid 必须使用列表返回的字符串邮件标识（itemId）')
    return uid
  }

  /** Folder table with IMAP-style paths; cached briefly so each call needs no extra round trip. */
  private async folderTable(name: string, signal?: AbortSignal, refresh = false): Promise<FolderEntry[]> {
    const hit = this.folderCache.get(name)
    if (!refresh && hit && Date.now() - hit.at < FOLDER_TTL_MS) return hit.rows
    const raw = await this.call(name, signal, session => this.client.findFolders(session, signal))
    const byId = new Map<string, OwaFolder>(raw.map(row => [row.id, row]))
    const paths = new Map<string, string>()
    const pathOf = (row: OwaFolder, depth = 0): string => {
      const known = paths.get(row.id)
      if (known !== undefined) return known
      const special = row.distinguishedId ? DISTINGUISHED[row.distinguishedId.toLowerCase()] : undefined
      const parent = row.parentId ? byId.get(row.parentId) : undefined
      const own = special?.path ?? String(row.name || row.id).replace(/\//g, '／')
      const path = special || !parent || depth > 32 ? own : pathOf(parent, depth + 1) + '/' + own
      paths.set(row.id, path)
      return path
    }
    const rows = raw.map(row => {
      const path = pathOf(row)
      const special = row.distinguishedId ? DISTINGUISHED[row.distinguishedId.toLowerCase()] : undefined
      const cut = path.lastIndexOf('/')
      return {
        id: row.id,
        path,
        name: special ? path : String(row.name || row.id),
        specialUse: special?.specialUse ?? '',
        parentPath: cut === -1 ? '' : path.slice(0, cut),
        ...(typeof row.unread === 'number' ? { unread: row.unread } : {}),
        ...(typeof row.total === 'number' ? { total: row.total } : {}),
        ...(row.distinguishedId ? { distinguished: row.distinguishedId.toLowerCase() } : {}),
      }
    })
    this.folderCache.set(name, { at: Date.now(), rows })
    return rows
  }
  /** Resolve a tool folder argument: an IMAP-style path, an item folder id, or a unique display name. */
  private async resolveFolder(name: string, folder: string, signal?: AbortSignal): Promise<FolderEntry> {
    const wanted = folder.trim() || this.account(name).inboxFolder
    const rows = await this.folderTable(name, signal)
    const lower = wanted.toLowerCase()
    const match = rows.find(row => row.path === wanted) ?? rows.find(row => row.id === wanted)
      ?? rows.find(row => row.path.toLowerCase() === lower)
      ?? rows.find(row => row.distinguished === lower)
    if (match) return match
    const named = rows.filter(row => row.name.toLowerCase() === lower)
    if (named.length === 1) return named[0]
    // A folder list without the distinguished marker still has the well-known
    // folders: hand the distinguished name to the server directly.
    const distinguished = Object.entries(DISTINGUISHED).find(([, value]) => value.path.toLowerCase() === lower)?.[0]
    if (distinguished) return { id: distinguished, path: DISTINGUISHED[distinguished].path, name: DISTINGUISHED[distinguished].path, specialUse: DISTINGUISHED[distinguished].specialUse, parentPath: '', distinguished }
    throw new Error('Outlook 网页文件夹不存在："' + wanted + '"；请用 email_folders 查看可用路径')
  }

  async folders(name: string, subscribed: boolean, signal?: AbortSignal, options: { refresh?: boolean } = {}): Promise<EmailFoldersResult> {
    const rows = await this.folderTable(name, signal, options.refresh === true)
    return {
      account: name,
      folders: rows.map((row): EmailFolderRow => ({
        name: row.name,
        path: row.path,
        specialUse: row.specialUse,
        subscribed: true,
        delimiter: '/',
        parentPath: row.parentPath,
        ...(row.unread !== undefined ? { unseen: row.unread } : {}),
      })),
    }
  }

  async list(name: string, folder: string, limit: number, offset: number, unread: boolean, since?: Date, until?: Date, signal?: AbortSignal): Promise<EmailListResult> {
    const target = await this.resolveFolder(name, folder, signal)
    const page = await this.call(name, signal, session => this.client.findItems(session, {
      folderId: target.id, limit, offset,
      ...(unread ? { unreadOnly: true } : {}),
      ...(since ? { since } : {}),
      ...(until ? { until } : {}),
    }, signal))
    const items = page.items.slice(0, limit)
    // The folder total is exact only for an unfiltered listing.
    const exactTotal = !unread && !since && !until && typeof target.total === 'number' ? target.total : undefined
    return {
      account: name,
      folder: target.path,
      uidValidity: 0,
      count: exactTotal ?? offset + items.length + (page.more ? 1 : 0),
      countExact: exactTotal !== undefined || !page.more,
      hasMore: page.more,
      messages: items.map(listRow),
    }
  }

  async search(name: string, query: string, folder: string, limit: number, offset: number, since?: Date, until?: Date, signal?: AbortSignal): Promise<EmailSearchResult> {
    const target = await this.resolveFolder(name, folder, signal)
    const page = await this.call(name, signal, session => this.client.findItemsByQuery(session, { folderId: target.id, query, limit, offset }, signal))
    const from = since?.getTime(), to = until?.getTime()
    // The server query has no date range; dates are filtered on the returned page.
    const rows = page.items.slice(0, limit).filter(item => {
      const ms = Date.parse(item.received ?? item.sent ?? '')
      if (Number.isNaN(ms)) return from === undefined && to === undefined
      return (from === undefined || ms >= from) && (to === undefined || ms <= to)
    })
    return {
      account: name,
      query,
      folder: target.path,
      offset,
      count: offset + rows.length + (page.more ? 1 : 0),
      countExact: !page.more && !since && !until,
      hasMore: page.more,
      messages: rows.map(listRow),
      searchSource: 'api',
      order: 'relevance',
    }
  }

  private async detail(name: string, uid: MessageRef, signal?: AbortSignal): Promise<OwaMessage> {
    const itemId = this.id(uid)
    return this.call(name, signal, session => this.client.getItem(session, { itemId }, signal))
  }

  private attachmentsOf(m: OwaMessage): EmailAttachmentMeta[] {
    return (m.attachments ?? []).map(a => ({
      filename: a.name || 'attachment',
      contentType: a.contentType || 'application/octet-stream',
      size: Number.isFinite(Number(a.size)) && Number(a.size) >= 0 ? Number(a.size) : 0,
      part: String(a.attachmentId),
      ...(typeof a.contentId === 'string' && a.contentId !== '' ? { contentId: a.contentId } : {}),
    }))
  }

  async read(name: string, uid: MessageRef, folder: string, signal?: AbortSignal, options: { markRead?: boolean } = {}): Promise<EmailReadResult> {
    const m = await this.detail(name, uid, signal)
    const attachments = this.attachmentsOf(m)
    const html = m.body?.type === 'html' ? m.body.value : undefined
    const plain = m.body?.type === 'text' ? m.body.value : undefined
    const rich = html ? richEmailBody(html, attachments) : undefined
    const body = truncateText(plain || stripHtml(html ?? '') || m.preview || '', this.settings.maxBodyChars)
    const seen = m.isRead === true
    const result: EmailReadResult = {
      account: name,
      uid: this.id(uid),
      folder: folder || this.account(name).inboxFolder,
      ...(rich ? { rich } : {}),
      date: dateOf(m),
      from: addresses(m.from ?? m.sender),
      to: addresses(m.to),
      cc: addresses(m.cc),
      subject: m.subject ?? '',
      text: body.text,
      truncated: body.truncated,
      seen,
      attachments,
    }
    // 打开即已读：与 IMAP/AgentMail 相同，由 markReadOnOpen 控制；同步失败不影响已取到的正文。
    if (options.markRead === true && !seen) {
      try {
        await this.call(name, signal, session => this.client.updateItem(session, { itemId: this.id(uid), isRead: true }, signal))
        result.seen = true
        result.markedRead = true
      } catch {
        signal?.throwIfAborted()
      }
    }
    return result
  }

  async mark(name: string, folder: string, uid: MessageRef, action: EmailMarkAction, target?: string, signal?: AbortSignal): Promise<EmailMarkResult> {
    const itemId = this.id(uid)
    const source = folder || this.account(name).inboxFolder
    if (action === 'move') {
      if (!target || !target.trim()) throw new Error('action=move 时需要 toFolder 参数（用 email_folders 查看可用文件夹）')
      const destination = await this.resolveFolder(name, target, signal)
      const moved = await this.call(name, signal, session => this.client.moveItem(session, { itemId, destinationFolderId: destination.id }, signal))
      this.folderCache.delete(name)
      return { account: name, folder: source, uid, action, seen: true, flagged: false, movedTo: destination.path,
        ...(moved?.itemId ? { movedItemId: String(moved.itemId) } : {}) }
    }
    const change = action === 'read' ? { isRead: true } : action === 'unread' ? { isRead: false }
      : action === 'star' ? { flag: true } : action === 'unstar' ? { flag: false } : undefined
    if (!change) throw new Error('不支持的操作：' + action)
    await this.call(name, signal, session => this.client.updateItem(session, { itemId, ...change }, signal))
    // Report the state after the change; a failed refresh falls back to what was just set.
    let seen = action === 'read' ? true : action === 'unread' ? false : undefined
    let flagged = action === 'star' ? true : action === 'unstar' ? false : undefined
    if (seen === undefined || flagged === undefined) {
      try {
        const now = await this.detail(name, itemId, signal)
        seen ??= now.isRead === true
        flagged ??= now.flagged === true
      } catch {
        signal?.throwIfAborted()
      }
    }
    return { account: name, folder: source, uid, action, seen: seen ?? false, flagged: flagged ?? false }
  }

  private cap(byteLimit?: number) {
    return Math.min(this.settings.maxAttachmentBytes, OWA_ATTACHMENT_BYTES, byteLimit ?? this.settings.maxAttachmentBytes)
  }

  private async fetchAttachment(name: string, attachmentId: string, cap: number, signal?: AbortSignal) {
    const file = await this.call(name, signal, session => this.client.getAttachment(session, { attachmentId, maxBytes: cap }, signal))
    if (file.content.length > cap) throw new Error('附件超过下载大小上限（Outlook 网页通道最多 ' + Math.floor(cap / 1024 / 1024) + ' MiB）')
    return file
  }

  async readInlineAttachment(name: string, uid: MessageRef, attachment: EmailAttachmentMeta, byteLimit: number, signal?: AbortSignal): Promise<Buffer> {
    this.id(uid)
    const file = await this.fetchAttachment(name, attachment.part, Math.min(byteLimit, this.cap()), signal)
    return Buffer.from(file.content)
  }

  async downloadAttachment(name: string, folder: string, uid: MessageRef, index: number, workspace?: string, signal?: AbortSignal, byteLimit?: number): Promise<EmailAttachmentResult> {
    const m = await this.detail(name, uid, signal)
    const attachment = m.attachments?.[index]
    if (!attachment || typeof attachment.attachmentId !== 'string' || !attachment.attachmentId) throw new Error('附件不存在，请重新打开邮件')
    const cap = this.cap(byteLimit)
    if (Number(attachment.size) > cap) throw new Error('附件超过下载大小上限（Outlook 网页通道最多 ' + Math.floor(cap / 1024 / 1024) + ' MiB）')
    const file = await this.fetchAttachment(name, attachment.attachmentId, cap, signal)
    const filename = sanitizeFilename(attachment.name || file.name || 'attachment')
    const dir = this.settings.downloadDirExplicit ? this.settings.downloadDir : workspace ? join(workspace, '.dsh-email-downloads') : this.settings.downloadDir
    await mkdir(dir, { recursive: true })
    const path = join(dir, randomUUID() + '-' + filename)
    const handle = await open(path, 'wx', 0o600)
    try {
      signal?.throwIfAborted()
      await handle.writeFile(file.content)
      signal?.throwIfAborted()
    } catch (error) {
      await handle.close().catch(() => {})
      await unlink(path).catch(() => {})
      throw error
    } finally {
      await handle.close().catch(() => {})
    }
    return { account: name, uid, filename, contentType: attachment.contentType || file.contentType || 'application/octet-stream', size: file.content.length, path }
  }

  /** Submit one message. `reference` threads a reply on the server; forwards and new mail omit it. */
  async send(name: string, to: string, subject: string, text: string, cc: string, attachments: Array<{ filename: string; content: Buffer; contentType?: string }>, signal?: AbortSignal, html?: string, reference?: { itemId: string; mode: EmailReplyMode }): Promise<EmailSendResult> {
    this.account(name)
    await assertRecipientsAllowed(to, cc, this.settings.recipientPolicies?.get(name))
    const normalized = await normalizeRecipients(to, cc)
    const toList = normalized.filter(row => row.field === 'to').map(row => row.address)
    const ccList = normalized.filter(row => row.field === 'cc').map(row => row.address)
    if (!toList.length) throw new Error('请填写有效收件人')
    const total = attachments.reduce((n, a) => n + a.content.length, 0)
    if (total > this.cap()) throw new Error('附件总大小超过上限（Outlook 网页通道最多 ' + Math.floor(this.cap() / 1024 / 1024) + ' MiB，且不超过设置上限）')
    const body = prepareMailBody(text, html)
    const message: OwaOutgoing = {
      to: toList,
      ...(ccList.length ? { cc: ccList } : {}),
      subject,
      bodyText: body.text,
      ...(body.html ? { bodyHtml: body.html } : {}),
      attachments: attachments.map(a => ({ name: a.filename, contentType: a.contentType || 'application/octet-stream', bytes: new Uint8Array(a.content) })),
      ...(reference ? { inReplyTo: reference.itemId, mode: reference.mode } : { mode: 'new' as const }),
    }
    const result = await this.call(name, signal, session => this.client.createItem(session, message, signal))
    return {
      account: name,
      messageId: String(result?.itemId ?? ''),
      accepted: normalized.map(row => row.address),
      rejected: [],
      response: 'Outlook 网页已接受提交；不表示收件方已投递成功',
    }
  }

  async sendPaths(name: string, to: string, subject: string, text: string, cc: string, paths: string[], signal?: AbortSignal, html?: string): Promise<EmailSendResult> {
    this.account(name)
    await assertRecipientsAllowed(to, cc, this.settings.recipientPolicies?.get(name))
    const files = await validateAttachmentPaths(paths, this.cap(), signal)
    const attachments: Array<{ filename: string; content: Buffer }> = []
    let remaining = this.cap()
    for (const { path } of files) {
      signal?.throwIfAborted()
      const handle = await openFile(path, constants.O_RDONLY | constants.O_NONBLOCK).catch(() => { throw new Error('附件路径不存在或不可读：' + path) })
      try {
        const info = await handle.stat()
        if (!info.isFile()) throw new Error('附件路径不是文件：' + path)
        if (info.size > remaining) throw new Error('附件总大小超过上限（Outlook 网页通道）')
        const content = await handle.readFile({ signal })
        remaining -= content.length
        if (remaining < 0) throw new Error('附件总大小超过上限（Outlook 网页通道）')
        attachments.push({ filename: basename(path), content })
      } finally {
        await handle.close()
      }
    }
    return this.send(name, to, subject, text, cc, attachments, signal, html)
  }

  async reply(name: string, folder: string, uid: MessageRef, mode: EmailReplyMode, text: string, to: string, cc: string | undefined, signal: AbortSignal | undefined, options: ReplyOptions, self: string[]): Promise<EmailReplyResult> {
    // Composing a reply is not opening the message; it must stay unread.
    const original = await this.read(name, uid, folder, signal, { markRead: false })
    const built = this.built(original, mode, self, text, to, options)
    const copy = replyCc(built, cc)
    // Reply, reply-all and forward all go through the server's own response
    // objects, which thread the message and append the original themselves.
    const sent = await this.send(name, built.to, built.subject, built.text, copy, [], signal, built.html, { itemId: this.id(uid), mode })
    return { ...sent, mode, originalUid: uid, to: built.to.split(','), ...(copy ? { cc: copy } : {}), subject: built.subject }
  }

  /**
   * Recipients and subject follow the shared reply rules; the body is only the
   * new text, because the server quotes the original under it.
   */
  built(original: EmailReadResult, mode: EmailReplyMode, self: string[], text: string, to: string, options: ReplyOptions) {
    const built = buildReplyMessage({ ...original, messageId: '', references: '' }, mode, self, text, to, options)
    const body = prepareMailBody(text, options.html)
    const { html: _quoted, ...rest } = built
    return { ...rest, text: body.text, ...(body.html ? { html: body.html } : {}) }
  }

  /** New-unread watch over the newest unread page: a baseline of ids, then only ids never reported. */
  async watch(name: string, folder: string, limit: number, scope: string, signal?: AbortSignal): Promise<EmailWatchResult> {
    const generation = this.watchGeneration
    const target = await this.resolveFolder(name, folder, signal)
    const page = await this.call(name, signal, session => this.client.findItems(session, { folderId: target.id, limit: 100, offset: 0, unreadOnly: true }, signal))
    if (generation !== this.watchGeneration) throw new Error('Outlook 网页账号已改变或关闭，请重试')
    const key = JSON.stringify([name, target.id, scope])
    const known = this.watches.get(key)
    const unread = page.items.filter(item => item.isRead !== true)
    const totalUnread = typeof target.unread === 'number' && !page.more ? Math.max(target.unread, unread.length) : unread.length
    if (!known) {
      this.watches.set(key, new Set(unread.map(item => String(item.itemId))))
      return { account: name, folder: target.path, firstRun: true, newCount: 0, messages: [], totalUnread, totalUnreadExact: !page.more }
    }
    const fresh = unread.filter(item => !known.has(String(item.itemId))).reverse().slice(0, limit)
    for (const item of fresh) known.add(String(item.itemId))
    // Forget ids that are no longer unread so the set stays bounded by the unread page.
    const current = new Set(unread.map(item => String(item.itemId)))
    for (const id of known) if (!current.has(id)) known.delete(id)
    this.folderCache.delete(name)
    return { account: name, folder: target.path, firstRun: false, newCount: fresh.length, messages: fresh.map(listRow), totalUnread, totalUnreadExact: !page.more }
  }

  clear() {
    this.watchGeneration++
    this.watches.clear()
    this.folderCache.clear()
  }
}
