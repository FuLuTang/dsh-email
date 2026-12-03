/**
 * EWS-over-JSON client that replays the requests Outlook on the web itself sends
 * to `service.svc?action=<Action>`, using a session captured by owa-session.ts.
 *
 * Every result is flattened into plain objects (no `__type` noise) and every
 * error message is built from fixed Chinese text plus server error codes, so
 * cookies and tokens never appear in errors or return values.
 */
import { type OwaSessionMaterial } from './owa-session.js';
export type OwaFetch = (input: string, init: RequestInit) => Promise<Response>;
export interface OwaClientOptions {
    fetch?: OwaFetch;
    now?: () => Date;
    /** Per-request timeout including reading the body. Default 30 s. */
    timeoutMs?: number;
    /** Response body cap. Default 16 MiB. */
    maxResponseBytes?: number;
    /** Raw attachment cap for downloads/uploads. Default 25 MiB. */
    maxAttachmentBytes?: number;
    requestServerVersion?: string;
}
export interface OwaCallOptions {
    maxResponseBytes?: number;
    tolerateItemErrors?: boolean;
    timeoutMs?: number;
}
export type OwaErrorCode = 'session-expired' | 'timeout' | 'aborted' | 'network' | 'http' | 'too-large' | 'protocol' | 'exchange' | 'invalid-argument';
export declare class OwaError extends Error {
    readonly code: OwaErrorCode;
    readonly details: {
        status?: number;
        responseCode?: string;
    };
    constructor(message: string, code: OwaErrorCode, details?: {
        status?: number;
        responseCode?: string;
    });
}
/** The pasted browser session no longer works; the user must copy a fresh cURL. */
export declare class OwaSessionExpiredError extends OwaError {
    readonly detectedAt?: string | undefined;
    readonly code: 'session-expired';
    constructor(reason: string, detectedAt?: string | undefined, details?: {
        status?: number;
        responseCode?: string;
    });
}
export interface OwaAddress {
    name?: string;
    address: string;
}
export interface OwaFolder {
    id: string;
    changeKey?: string;
    parentId?: string;
    name: string;
    distinguishedId?: string;
    folderClass?: string;
    total?: number;
    unread?: number;
    childCount?: number;
}
export interface OwaItemSummary {
    itemId: string;
    changeKey?: string;
    itemClass?: string;
    subject: string;
    from?: OwaAddress;
    sender?: OwaAddress;
    displayTo?: string;
    received?: string;
    sent?: string;
    isRead: boolean;
    hasAttachments: boolean;
    flagged: boolean;
    importance?: string;
    size?: number;
    folderId?: string;
    conversationId?: string;
    preview?: string;
}
export interface OwaAttachmentInfo {
    attachmentId: string;
    name: string;
    contentType?: string;
    size?: number;
    isInline: boolean;
    contentId?: string;
    kind: 'file' | 'item';
}
export interface OwaMessage extends OwaItemSummary {
    to: OwaAddress[];
    cc: OwaAddress[];
    bcc: OwaAddress[];
    replyTo: OwaAddress[];
    internetMessageId?: string;
    inReplyTo?: string;
    references?: string;
    body?: {
        type: 'text' | 'html';
        value: string;
    };
    attachments: OwaAttachmentInfo[];
}
export interface OwaPage<T> {
    items: T[];
    total?: number;
    offset: number;
    more: boolean;
}
export interface OwaAttachmentContent {
    attachmentId: string;
    name: string;
    contentType: string;
    size: number;
    isInline: boolean;
    contentId?: string;
    content: Buffer;
    kind: 'file' | 'item';
}
export interface OwaOutgoingAttachment {
    name: string;
    contentType?: string;
    bytes: Uint8Array;
    contentId?: string;
    isInline?: boolean;
}
export interface OwaOutgoing {
    to: string[];
    cc?: string[];
    bcc?: string[];
    subject: string;
    bodyText?: string;
    bodyHtml?: string;
    attachments?: OwaOutgoingAttachment[];
    /** Original itemId for reply / reply-all / forward. */
    inReplyTo?: string;
    inReplyToChangeKey?: string;
    mode?: 'new' | 'reply' | 'reply-all' | 'forward';
    /** Default true: SendAndSaveCopy into sentitems. */
    saveCopy?: boolean;
}
export declare const OWA_DISTINGUISHED_FOLDERS: readonly ["inbox", "sentitems", "drafts", "deleteditems", "junkemail", "archive", "msgfolderroot", "outbox"];
/** Exchange JSON data-contract name OWA uses for IndexedPageItemView paging. */
export declare const OWA_PAGING_TYPE = "IndexedPageView:#Exchange";
type Json = Record<string, any>;
/** Exchange JSON dates: ISO with Z/offset, offset-less (we requested UTC), or WCF `/Date(ms)/`. */
export declare function owaDate(value: unknown): string | undefined;
/** DistinguishedFolderId for well-known names, FolderId otherwise. */
export declare function owaFolderRef(folderId: string): Json;
/** Parse 'a@b' or 'Name <a@b>' into an Exchange EmailAddress. */
export declare function owaRecipient(text: string): Json;
/** Response messages of a service.svc JSON reply (Body.ResponseMessages.Items, or Body itself). */
export declare function owaResponseItems(json: unknown): Json[];
export declare class OwaClient {
    private readonly fetchImpl;
    private readonly now;
    private readonly timeoutMs;
    private readonly maxResponseBytes;
    private readonly maxAttachmentBytes;
    private readonly serverVersion;
    constructor(options?: OwaClientOptions);
    /** Build the JSON envelope OWA itself sends. */
    envelope(action: string, body: Json): Json;
    private headers;
    /** Fetch with timeout, abort forwarding, manual redirects and a streamed size cap. */
    private request;
    private expired;
    /** Detect login redirects / canary failures in any HTTP response. */
    private checkHttp;
    private checkItems;
    private exchangeError;
    /** POST one EWS-over-JSON action. Throws OwaSessionExpiredError / OwaError; returns the parsed JSON root. */
    call(session: OwaSessionMaterial, action: string, body: Json, signal?: AbortSignal, options?: OwaCallOptions): Promise<Json>;
    private first;
    /** All mail folders below msgfolderroot (deep), with well-known names resolved when possible. */
    findFolders(session: OwaSessionMaterial, signal?: AbortSignal): Promise<OwaFolder[]>;
    private restriction;
    private findBody;
    private page;
    /** Newest first. `since`/`until` are inclusive instants on DateTimeReceived. */
    findItems(session: OwaSessionMaterial, options: {
        folderId: string;
        limit?: number;
        offset?: number;
        unreadOnly?: boolean;
        since?: Date | string;
        until?: Date | string;
    }, signal?: AbortSignal): Promise<OwaPage<OwaItemSummary>>;
    /** AQS search (subject, body, sender ...). Falls back to Subject/Body substring restriction if AQS is rejected. */
    findItemsByQuery(session: OwaSessionMaterial, options: {
        folderId: string;
        query: string;
        limit?: number;
        offset?: number;
    }, signal?: AbortSignal): Promise<OwaPage<OwaItemSummary>>;
    /** One message with recipients, body (Text by default) and attachment metadata. */
    getItem(session: OwaSessionMaterial, options: {
        itemId: string;
        bodyType?: 'Text' | 'HTML' | 'Best';
    }, signal?: AbortSignal): Promise<OwaMessage>;
    /** Raw RFC 822 bytes of a message (MimeContent), for reuse with a MIME parser. */
    getItemMime(session: OwaSessionMaterial, options: {
        itemId: string;
        maxBytes?: number;
    }, signal?: AbortSignal): Promise<Buffer>;
    updateItem(session: OwaSessionMaterial, options: {
        itemId: string;
        changeKey?: string;
        isRead?: boolean;
        flag?: boolean;
    }, signal?: AbortSignal): Promise<{
        itemId: string;
        changeKey?: string;
    }>;
    /** Returns the new itemId when Exchange reports one (ids change on move). */
    moveItem(session: OwaSessionMaterial, options: {
        itemId: string;
        destinationFolderId: string;
    }, signal?: AbortSignal): Promise<{
        itemId?: string;
        changeKey?: string;
    }>;
    deleteItem(session: OwaSessionMaterial, options: {
        itemId: string;
        mode?: 'MoveToDeletedItems' | 'SoftDelete' | 'HardDelete';
    }, signal?: AbortSignal): Promise<void>;
    private attachmentsPayload;
    /** Attach files to a draft; returns the draft's new ChangeKey (required by SendItem). */
    createAttachment(session: OwaSessionMaterial, options: {
        parentItemId: string;
        parentChangeKey?: string;
        attachments: OwaOutgoingAttachment[];
    }, signal?: AbortSignal): Promise<{
        attachmentIds: string[];
        itemId: string;
        changeKey?: string;
    }>;
    /** Download one attachment through GetAttachment (base64 in JSON); ItemAttachments come back as RFC 822. */
    getAttachment(session: OwaSessionMaterial, options: {
        attachmentId: string;
        maxBytes?: number;
    }, signal?: AbortSignal): Promise<OwaAttachmentContent>;
    /** Streamed raw download via OWA's `service.svc/s/GetFileAttachment` (no base64 overhead). */
    downloadAttachment(session: OwaSessionMaterial, options: {
        attachmentId: string;
        maxBytes?: number;
    }, signal?: AbortSignal): Promise<{
        content: Buffer;
        contentType: string;
        filename?: string;
    }>;
    private messageFields;
    private bodyContent;
    /**
     * Send a new message, reply, reply-all or forward. With attachments the
     * message is saved as a draft first, files are added, then SendItem is used.
     */
    createItem(session: OwaSessionMaterial, outgoing: OwaOutgoing, signal?: AbortSignal): Promise<{
        itemId?: string;
        changeKey?: string;
    }>;
    sendItem(session: OwaSessionMaterial, options: {
        itemId: string;
        changeKey?: string;
        saveCopy?: boolean;
    }, signal?: AbortSignal): Promise<void>;
}
export {};
