import { OwaClient } from './owa-client.js';
import { type OwaSessionMaterial } from './owa-session.js';
import { type ResolvedEmailSettings } from './config.js';
import type { ReplyOptions } from './reply-locale.js';
import type { EmailAttachmentMeta, EmailAttachmentResult, EmailFoldersResult, EmailListResult, EmailMarkAction, EmailMarkResult, EmailReadResult, EmailReplyMode, EmailReplyResult, EmailSearchResult, EmailSendResult, EmailWatchResult } from './types.js';
type MessageRef = number | string;
/**
 * The slice of OwaClient this service uses. Declared structurally so tests and
 * embedders can hand in a fake; the real client must stay assignable to it.
 */
export type OwaClientLike = Pick<OwaClient, 'findFolders' | 'findItems' | 'findItemsByQuery' | 'getItem' | 'updateItem' | 'moveItem' | 'createItem' | 'getAttachment'>;
export interface OwaMailDependencies {
    client?: OwaClientLike;
    /** Session lookup; defaults to the on-disk session store. */
    session?: (account: string) => OwaSessionMaterial | undefined;
    /** Called when the server rejected a session; defaults to flagging the stored session. */
    expired?: (account: string) => void;
    fetch?: typeof fetch;
}
/** What the user has to do when an account has no usable session yet. */
export declare const OWA_CONNECT_HINT = "\u5728\u6D4F\u89C8\u5668\u767B\u5F55 Outlook \u7F51\u9875 \u2192 \u6253\u5F00\u5F00\u53D1\u8005\u5DE5\u5177\u300C\u7F51\u7EDC\u300D\u9762\u677F \u2192 \u53F3\u952E\u4E00\u6761 service.svc?action=\u2026 \u8BF7\u6C42\u300C\u590D\u5236\u4E3A cURL\u300D\u2192 \u7C98\u8D34\u5230\u300C\u8BBE\u7F6E \u2192 \u90AE\u4EF6\u300D\u8BE5\u8D26\u53F7\u5361\u7247\u7684\u300C\u8FDE\u63A5 Outlook \u7F51\u9875\u300D";
/** Card/health view of one account's stored session; never exposes its contents. */
export declare function owaConnection(account: string): {
    connected: boolean;
    capturedAt?: string;
    possiblyExpired: boolean;
};
/**
 * Outlook-web transport: every operation is one service.svc call made with the
 * session the user captured from their own browser. Item ids are opaque
 * strings and stay unchanged from list to read/mark/reply, like AgentMail ids.
 */
export declare class OwaMailService {
    private settings;
    private client;
    private lookup;
    private expired;
    private folderCache;
    private watches;
    private watchGeneration;
    constructor(settings: ResolvedEmailSettings, dependencies?: OwaMailDependencies);
    private account;
    private session;
    /** Run one client call; translate an expired session and keep credentials out of messages. */
    private call;
    private id;
    /** Folder table with IMAP-style paths; cached briefly so each call needs no extra round trip. */
    private folderTable;
    /** Resolve a tool folder argument: an IMAP-style path, an item folder id, or a unique display name. */
    private resolveFolder;
    folders(name: string, subscribed: boolean, signal?: AbortSignal, options?: {
        refresh?: boolean;
    }): Promise<EmailFoldersResult>;
    list(name: string, folder: string, limit: number, offset: number, unread: boolean, since?: Date, until?: Date, signal?: AbortSignal): Promise<EmailListResult>;
    search(name: string, query: string, folder: string, limit: number, offset: number, since?: Date, until?: Date, signal?: AbortSignal): Promise<EmailSearchResult>;
    private detail;
    private attachmentsOf;
    read(name: string, uid: MessageRef, folder: string, signal?: AbortSignal, options?: {
        markRead?: boolean;
    }): Promise<EmailReadResult>;
    mark(name: string, folder: string, uid: MessageRef, action: EmailMarkAction, target?: string, signal?: AbortSignal): Promise<EmailMarkResult>;
    private cap;
    private fetchAttachment;
    readInlineAttachment(name: string, uid: MessageRef, attachment: EmailAttachmentMeta, byteLimit: number, signal?: AbortSignal): Promise<Buffer>;
    downloadAttachment(name: string, folder: string, uid: MessageRef, index: number, workspace?: string, signal?: AbortSignal, byteLimit?: number): Promise<EmailAttachmentResult>;
    /** Submit one message. `reference` threads a reply on the server; forwards and new mail omit it. */
    send(name: string, to: string, subject: string, text: string, cc: string, attachments: Array<{
        filename: string;
        content: Buffer;
        contentType?: string;
    }>, signal?: AbortSignal, html?: string, reference?: {
        itemId: string;
        mode: EmailReplyMode;
    }): Promise<EmailSendResult>;
    sendPaths(name: string, to: string, subject: string, text: string, cc: string, paths: string[], signal?: AbortSignal, html?: string): Promise<EmailSendResult>;
    reply(name: string, folder: string, uid: MessageRef, mode: EmailReplyMode, text: string, to: string, cc: string | undefined, signal: AbortSignal | undefined, options: ReplyOptions, self: string[]): Promise<EmailReplyResult>;
    /**
     * Recipients and subject follow the shared reply rules; the body is only the
     * new text, because the server quotes the original under it.
     */
    built(original: EmailReadResult, mode: EmailReplyMode, self: string[], text: string, to: string, options: ReplyOptions): {
        html?: string | undefined;
        text: string;
        to: string;
        cc?: string;
        subject: string;
        inReplyTo?: string;
        references?: string;
    };
    /** New-unread watch over the newest unread page: a baseline of ids, then only ids never reported. */
    watch(name: string, folder: string, limit: number, scope: string, signal?: AbortSignal): Promise<EmailWatchResult>;
    clear(): void;
}
export {};
