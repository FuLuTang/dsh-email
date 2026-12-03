/** Hosts (and their subdomains) that may receive the captured cookies. */
export declare const OWA_ALLOWED_HOSTS: readonly ["outlook.office.com", "outlook.office365.com", "outlook.cloud.microsoft", "attachments.office.net"];
/** Cookies are usually valid for hours; after this age the status flags a possible expiry. */
export declare const OWA_SESSION_STALE_MS: number;
export interface OwaSessionMaterial {
    /** Full captured request URL (https, allowed host). */
    url: string;
    host: string;
    path: string;
    /** Lower-case header names → values: cookie, x-owa-canary, x-anchormailbox, authorization, ... */
    headers: Record<string, string>;
    anchorMailbox?: string;
    /** ISO timestamp of the paste. */
    capturedAt: string;
}
export interface OwaSessionStatus {
    exists: boolean;
    /** False when the file exists but cannot be used (damaged or tampered). */
    valid: boolean;
    capturedAt?: string;
    ageMs?: number;
    /** Old capture, or a call already reported the session as expired. */
    possiblyExpired: boolean;
    expiredAt?: string;
    hasCanary: boolean;
    hasAuthorization: boolean;
    host?: string;
    anchorMailbox?: string;
}
export type OwaSessionErrorCode = 'curl-invalid' | 'url-invalid' | 'host-denied' | 'not-https' | 'static-resource' | 'cookie-missing' | 'session-corrupt' | 'account-invalid' | 'storage';
export declare class OwaSessionError extends Error {
    readonly code: OwaSessionErrorCode;
    constructor(message: string, code: OwaSessionErrorCode);
}
/** Split a bash-style command line into words (quotes, $'...', backslash-newline continuation). */
export declare function shellWords(text: string): string[];
/** True when `hostname` is one of the allowed service hosts or their subdomain (exact suffix match). */
export declare function isAllowedOwaHost(hostname: string): boolean;
/** Parse "Copy as cURL" (Chrome/Edge bash, Firefox) into session material. */
export declare function parseOwaCurl(text: string, now?: () => Date): OwaSessionMaterial;
/** service.svc root URL with the original query (e.g. app=Mail) but without `action`. */
export declare function resolveOwaActionUrl(material: Pick<OwaSessionMaterial, 'url'>): string;
export interface OwaStoreOptions {
    home?: string;
}
export declare function owaSessionDir(options?: OwaStoreOptions): string;
/** Stable, path-safe file name: readable ASCII slug plus a hash of the exact account name. */
export declare function owaSessionFileName(account: string): string;
export declare function owaSessionFile(account: string, options?: OwaStoreOptions): string;
/** Returns undefined when nothing is stored; throws OwaSessionError('session-corrupt') on damaged files. */
export declare function readOwaSession(account: string, options?: OwaStoreOptions): OwaSessionMaterial | undefined;
export declare function writeOwaSession(account: string, material: OwaSessionMaterial, options?: OwaStoreOptions): void;
/** Remove the stored session; returns whether a file existed. */
export declare function deleteOwaSession(account: string, options?: OwaStoreOptions): boolean;
/** Record that a call saw the session expire, so status can tell the user to paste again. */
export declare function markOwaSessionExpired(account: string, options?: OwaStoreOptions & {
    now?: () => Date;
}): void;
/** Secret-free summary for UI and health checks. */
export declare function owaSessionStatus(account: string, options?: OwaStoreOptions & {
    now?: () => Date;
    staleMs?: number;
}): OwaSessionStatus;
