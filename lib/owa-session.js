/**
 * Outlook on the web session material: the user copies one `service.svc?action=...`
 * request from the browser DevTools as cURL, and this module turns it into the
 * minimal credentials needed to replay EWS-over-JSON calls (URL, Cookie,
 * X-OWA-CANARY, X-AnchorMailbox, optional Bearer token).
 *
 * Secrets never leave this module through errors or status values: messages are
 * built from fixed Chinese text, and status reports only booleans.
 */
import { createHash, randomUUID } from 'node:crypto';
import { chmodSync, closeSync, fsyncSync, mkdirSync, openSync, readFileSync, renameSync, statSync, unlinkSync, writeSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';
/** Hosts (and their subdomains) that may receive the captured cookies. */
export const OWA_ALLOWED_HOSTS = ['outlook.office.com', 'outlook.office365.com', 'outlook.cloud.microsoft', 'attachments.office.net'];
/** Headers kept from the pasted request; everything else is dropped. */
const KEPT_HEADERS = new Set(['cookie', 'x-owa-canary', 'x-anchormailbox', 'authorization', 'x-ms-appname', 'x-clientid', 'prefer', 'content-type', 'action']);
const MAX_CURL_BYTES = 512 * 1024;
const MAX_SESSION_FILE_BYTES = 1024 * 1024;
/** Cookies are usually valid for hours; after this age the status flags a possible expiry. */
export const OWA_SESSION_STALE_MS = 24 * 60 * 60 * 1000;
export class OwaSessionError extends Error {
    code;
    constructor(message, code) {
        super(message);
        this.code = code;
        this.name = 'OwaSessionError';
    }
}
const HINT = '常见原因：复制了静态资源（.js/.css/图片）请求、复制了别的网站的请求，或复制时缺少 Cookie。请在 Outlook 网页的开发者工具「网络」面板里，右键一条 service.svc?action=… 的请求，选择「复制为 cURL (bash)」后整段粘贴。';
/** Split a bash-style command line into words (quotes, $'...', backslash-newline continuation). */
export function shellWords(text) {
    const words = [];
    let current = '', started = false, i = 0;
    const push = () => { if (started)
        words.push(current); current = ''; started = false; };
    while (i < text.length) {
        const c = text[i];
        if (c === '\\' && (text[i + 1] === '\n' || (text[i + 1] === '\r' && text[i + 2] === '\n'))) {
            i += text[i + 1] === '\r' ? 3 : 2;
            continue;
        }
        // Windows cmd "Copy as cURL (cmd)" continuation: caret at end of line.
        if (c === '^' && !started && (text[i + 1] === '\n' || (text[i + 1] === '\r' && text[i + 2] === '\n'))) {
            i += text[i + 1] === '\r' ? 3 : 2;
            continue;
        }
        if (c === ' ' || c === '\t' || c === '\n' || c === '\r') {
            push();
            i++;
            continue;
        }
        started = true;
        if (c === '\\') {
            if (i + 1 < text.length)
                current += text[i + 1];
            i += 2;
            continue;
        }
        if (c === "'") {
            const end = text.indexOf("'", i + 1);
            if (end < 0)
                throw new OwaSessionError('cURL 文本的单引号没有闭合，可能只复制了一部分。' + HINT, 'curl-invalid');
            current += text.slice(i + 1, end);
            i = end + 1;
            continue;
        }
        if (c === '$' && text[i + 1] === "'") {
            const [value, next] = ansiC(text, i + 2);
            current += value;
            i = next;
            continue;
        }
        if (c === '"') {
            i++;
            let closed = false;
            while (i < text.length) {
                const d = text[i];
                if (d === '"') {
                    closed = true;
                    i++;
                    break;
                }
                if (d === '\\' && i + 1 < text.length) {
                    const e = text[i + 1];
                    if (e === '\n') {
                        i += 2;
                        continue;
                    }
                    if ('"\\$`'.includes(e)) {
                        current += e;
                        i += 2;
                        continue;
                    }
                }
                current += d;
                i++;
            }
            if (!closed)
                throw new OwaSessionError('cURL 文本的双引号没有闭合，可能只复制了一部分。' + HINT, 'curl-invalid');
            continue;
        }
        current += c;
        i++;
    }
    push();
    return words;
}
function ansiC(text, start) {
    let out = '', i = start;
    const simple = { n: '\n', t: '\t', r: '\r', a: '\x07', b: '\b', e: '\x1b', E: '\x1b', f: '\f', v: '\v', '\\': '\\', "'": "'", '"': '"', '?': '?' };
    while (i < text.length) {
        const c = text[i];
        if (c === "'")
            return [out, i + 1];
        if (c !== '\\') {
            out += c;
            i++;
            continue;
        }
        const e = text[i + 1];
        if (e === undefined)
            break;
        if (e in simple) {
            out += simple[e];
            i += 2;
            continue;
        }
        const hex = (len, from) => { const m = /^[0-9a-fA-F]+/.exec(text.slice(from, from + len)); return m ? m[0] : ''; };
        if (e === 'x') {
            const h = hex(2, i + 2);
            if (h) {
                out += String.fromCharCode(parseInt(h, 16));
                i += 2 + h.length;
                continue;
            }
        }
        if (e === 'u' || e === 'U') {
            const h = hex(e === 'u' ? 4 : 8, i + 2);
            if (h) {
                const cp = parseInt(h, 16);
                out += cp <= 0x10ffff ? String.fromCodePoint(cp) : '';
                i += 2 + h.length;
                continue;
            }
        }
        if (/[0-7]/.test(e)) {
            const m = /^[0-7]{1,3}/.exec(text.slice(i + 1))[0];
            out += String.fromCharCode(parseInt(m, 8));
            i += 1 + m.length;
            continue;
        }
        out += '\\' + e;
        i += 2;
    }
    throw new OwaSessionError("cURL 文本的 $'…' 引号没有闭合，可能只复制了一部分。" + HINT, 'curl-invalid');
}
const VALUE_OPTIONS = new Set(['-H', '--header', '-b', '--cookie', '-d', '--data', '--data-raw', '--data-binary', '--data-ascii', '--data-urlencode', '-X', '--request', '--url', '-A', '--user-agent', '-e', '--referer', '-u', '--user', '-o', '--output', '-x', '--proxy', '-m', '--max-time', '--connect-timeout', '-w', '--write-out', '-T', '--upload-file', '--resolve', '--retry', '-F', '--form', '--cacert', '--cert', '--key', '--limit-rate', '--max-redirs', '-r', '--range', '-c', '--cookie-jar']);
/** True when `hostname` is one of the allowed service hosts or their subdomain (exact suffix match). */
export function isAllowedOwaHost(hostname) {
    const host = hostname.toLowerCase().replace(/\.$/, '');
    return OWA_ALLOWED_HOSTS.some(allowed => host === allowed || host.endsWith('.' + allowed));
}
function checkedUrl(raw) {
    let url;
    try {
        url = new URL(raw);
    }
    catch {
        throw new OwaSessionError('无法识别 cURL 里的请求地址。' + HINT, 'url-invalid');
    }
    if (url.protocol !== 'https:')
        throw new OwaSessionError('只接受 HTTPS 的 Outlook 网页请求，粘贴的地址不是 https://。' + HINT, 'not-https');
    if (url.username || url.password || (url.port !== '' && url.port !== '443'))
        throw new OwaSessionError('请求地址包含账号或非标准端口，不像 Outlook 网页自己的请求。' + HINT, 'url-invalid');
    if (!isAllowedOwaHost(url.hostname))
        throw new OwaSessionError(`请求地址的域名 ${url.hostname} 不是 Outlook 网页服务（只接受 outlook.office.com、outlook.office365.com、outlook.cloud.microsoft、attachments.office.net 及其子域）。` + HINT, 'host-denied');
    return url;
}
function parseCookiePairs(cookie) {
    const pairs = [];
    for (const part of cookie.split(';')) {
        const eq = part.indexOf('=');
        if (eq <= 0)
            continue;
        const name = part.slice(0, eq).trim(), value = part.slice(eq + 1).trim();
        if (name && value && !/[\s\0\r\n]/.test(name) && !/[\0\r\n]/.test(value))
            pairs.push([name, value]);
    }
    return pairs;
}
/** Parse "Copy as cURL" (Chrome/Edge bash, Firefox) into session material. */
export function parseOwaCurl(text, now = () => new Date()) {
    if (typeof text !== 'string' || !text.trim())
        throw new OwaSessionError('没有粘贴任何内容。' + HINT, 'curl-invalid');
    if (Buffer.byteLength(text) > MAX_CURL_BYTES)
        throw new OwaSessionError('粘贴的 cURL 超过 512 KiB，请只复制一条请求。', 'curl-invalid');
    const words = shellWords(text.trim().replace(/^\$\s+/, ''));
    if (!words.length || !/^curl(\.exe)?$/i.test(words[0]))
        throw new OwaSessionError('粘贴内容不是以 curl 开头的命令。' + HINT, 'curl-invalid');
    let rawUrl;
    const headers = {};
    const cookies = [];
    for (let i = 1; i < words.length; i++) {
        const word = words[i];
        if (word.startsWith('-') && word !== '-') {
            if (!VALUE_OPTIONS.has(word))
                continue;
            const value = words[++i];
            if (value === undefined)
                break;
            if (word === '-H' || word === '--header') {
                const colon = value.indexOf(':');
                if (colon <= 0)
                    continue;
                const name = value.slice(0, colon).trim().toLowerCase(), headerValue = value.slice(colon + 1).trim();
                if (/[\r\n\0]/.test(headerValue))
                    continue;
                if (name === 'cookie') {
                    if (headerValue)
                        cookies.push(headerValue);
                }
                else if (KEPT_HEADERS.has(name) && headerValue)
                    headers[name] = headerValue;
            }
            else if (word === '-b' || word === '--cookie') {
                // A value without '=' is a cookie file name in curl; ignore it.
                if (value.includes('=') && !/[\r\n\0]/.test(value))
                    cookies.push(value.trim());
            }
            else if (word === '--url')
                rawUrl ??= value;
            continue;
        }
        if (rawUrl === undefined && /^[a-z][a-z0-9+.-]*:\/\//i.test(word))
            rawUrl = word;
    }
    if (rawUrl === undefined)
        throw new OwaSessionError('cURL 里没有找到请求地址。' + HINT, 'url-invalid');
    const url = checkedUrl(rawUrl);
    const host = url.hostname.toLowerCase();
    const lowerPath = url.pathname.toLowerCase();
    if (/\.(js|mjs|css|png|jpe?g|gif|svg|webp|ico|woff2?|ttf|map|json|html?)$/.test(lowerPath))
        throw new OwaSessionError('复制的是静态资源请求，不是邮件接口请求。' + HINT, 'static-resource');
    if (!host.endsWith('attachments.office.net') && !/\/service\.svc(\/|$)/.test(lowerPath))
        throw new OwaSessionError('复制的请求不是 service.svc 接口（地址里没有 service.svc）。' + HINT, 'static-resource');
    const pairs = parseCookiePairs(cookies.join('; '));
    if (!pairs.length)
        throw new OwaSessionError('cURL 里没有 Cookie，无法证明登录状态。浏览器有时会省略 Cookie：请确认复制的是「复制为 cURL (bash)」，而不是「复制为 fetch」或仅复制 URL。' + HINT, 'cookie-missing');
    // De-duplicate cookie names (last one wins, like a browser jar would send once).
    const jar = new Map();
    for (const [name, value] of pairs)
        jar.set(name, value);
    headers.cookie = [...jar].map(([name, value]) => `${name}=${value}`).join('; ');
    // OWA mirrors the canary in a cookie; fall back to it when the header was not copied.
    if (!headers['x-owa-canary']) {
        const canary = [...jar].find(([name]) => name.toLowerCase() === 'x-owa-canary')?.[1];
        if (canary)
            headers['x-owa-canary'] = canary;
    }
    if (headers.authorization && !/^bearer\s+\S+/i.test(headers.authorization))
        delete headers.authorization;
    const material = { url: url.toString(), host, path: url.pathname, headers, capturedAt: now().toISOString() };
    if (headers['x-anchormailbox'])
        material.anchorMailbox = headers['x-anchormailbox'];
    return material;
}
/** service.svc root URL with the original query (e.g. app=Mail) but without `action`. */
export function resolveOwaActionUrl(material) {
    const url = checkedUrl(material.url);
    const match = /^(.*?\/service\.svc)(?:\/.*)?$/i.exec(url.pathname);
    if (!match)
        throw new OwaSessionError('保存的 Outlook 网页会话不是 service.svc 接口地址，请重新复制一条 service.svc?action=… 请求。', 'static-resource');
    // A query copied from a sub-endpoint (e.g. /s/GetFileAttachment?id=...) does not belong to the root.
    if (url.pathname !== match[1])
        url.search = '';
    url.pathname = match[1];
    url.searchParams.delete('action');
    url.hash = '';
    return url.toString();
}
export function owaSessionDir(options = {}) {
    const home = options.home ?? (process.env.DSH_HOME?.trim() || join(homedir(), '.dsh'));
    return resolve(home, 'data/dsh-email/owa');
}
/** Stable, path-safe file name: readable ASCII slug plus a hash of the exact account name. */
export function owaSessionFileName(account) {
    if (typeof account !== 'string' || !account.trim() || account.length > 200 || account.includes('\0'))
        throw new OwaSessionError('账号名无效，无法保存 Outlook 网页会话。', 'account-invalid');
    const slug = account.normalize('NFKC').replace(/[^A-Za-z0-9_-]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40);
    const hash = createHash('sha256').update(account, 'utf8').digest('hex').slice(0, 16);
    return (slug ? slug + '-' : '') + hash + '.json';
}
export function owaSessionFile(account, options = {}) {
    return join(owaSessionDir(options), owaSessionFileName(account));
}
const isRecord = (value) => value !== null && typeof value === 'object' && !Array.isArray(value);
function validMaterial(value) {
    const corrupt = () => new OwaSessionError('保存的 Outlook 网页会话文件已损坏或被改动，请重新粘贴 cURL。', 'session-corrupt');
    if (!isRecord(value) || typeof value.url !== 'string' || !isRecord(value.headers) || typeof value.capturedAt !== 'string' || Number.isNaN(Date.parse(value.capturedAt)))
        throw corrupt();
    let url;
    try {
        url = checkedUrl(value.url);
    }
    catch {
        throw corrupt();
    }
    const headers = {};
    for (const [name, headerValue] of Object.entries(value.headers)) {
        const lower = name.toLowerCase();
        if (!KEPT_HEADERS.has(lower))
            continue;
        if (typeof headerValue !== 'string' || /[\r\n\0]/.test(headerValue))
            throw corrupt();
        headers[lower] = headerValue;
    }
    if (!headers.cookie || !parseCookiePairs(headers.cookie).length)
        throw corrupt();
    const material = { url: url.toString(), host: url.hostname.toLowerCase(), path: url.pathname, headers, capturedAt: new Date(value.capturedAt).toISOString() };
    if (typeof value.anchorMailbox === 'string' && value.anchorMailbox)
        material.anchorMailbox = value.anchorMailbox;
    return material;
}
function readDocument(account, options) {
    const file = owaSessionFile(account, options);
    let raw;
    try {
        if (statSync(file).size > MAX_SESSION_FILE_BYTES)
            throw new OwaSessionError('保存的 Outlook 网页会话文件异常过大，请删除后重新粘贴 cURL。', 'session-corrupt');
        raw = readFileSync(file, 'utf8');
    }
    catch (error) {
        if (error.code === 'ENOENT')
            return undefined;
        if (error instanceof OwaSessionError)
            throw error;
        throw new OwaSessionError('无法读取保存的 Outlook 网页会话文件，请检查文件权限。', 'storage');
    }
    let doc;
    try {
        doc = JSON.parse(raw);
    }
    catch {
        throw new OwaSessionError('保存的 Outlook 网页会话文件已损坏，请重新粘贴 cURL。', 'session-corrupt');
    }
    if (!isRecord(doc) || doc.version !== 1 || doc.account !== account)
        throw new OwaSessionError('保存的 Outlook 网页会话文件已损坏或不属于该账号，请重新粘贴 cURL。', 'session-corrupt');
    const result = { version: 1, account, material: validMaterial(doc.material) };
    if (typeof doc.expiredAt === 'string' && !Number.isNaN(Date.parse(doc.expiredAt)))
        result.expiredAt = doc.expiredAt;
    return result;
}
function writeDocument(doc, options) {
    const dir = owaSessionDir(options), file = owaSessionFile(doc.account, options);
    const temp = `${file}.${randomUUID()}.tmp`;
    try {
        mkdirSync(dir, { recursive: true, mode: 0o700 });
        if (process.platform !== 'win32')
            chmodSync(dir, 0o700);
        const fd = openSync(temp, 'wx', 0o600);
        try {
            writeSync(fd, JSON.stringify(doc) + '\n');
            fsyncSync(fd);
        }
        finally {
            closeSync(fd);
        }
        renameSync(temp, file);
        if (process.platform !== 'win32')
            chmodSync(file, 0o600);
    }
    catch {
        try {
            unlinkSync(temp);
        }
        catch { /* temp may not exist */ }
        throw new OwaSessionError('无法保存 Outlook 网页会话文件，请检查 DSH 数据目录的权限与磁盘空间。', 'storage');
    }
}
/** Returns undefined when nothing is stored; throws OwaSessionError('session-corrupt') on damaged files. */
export function readOwaSession(account, options = {}) {
    return readDocument(account, options)?.material;
}
export function writeOwaSession(account, material, options = {}) {
    owaSessionFileName(account);
    writeDocument({ version: 1, account, material: validMaterial(material) }, options);
}
/** Remove the stored session; returns whether a file existed. */
export function deleteOwaSession(account, options = {}) {
    try {
        unlinkSync(owaSessionFile(account, options));
        return true;
    }
    catch (error) {
        if (error.code === 'ENOENT')
            return false;
        if (error instanceof OwaSessionError)
            throw error;
        throw new OwaSessionError('无法删除 Outlook 网页会话文件，请检查文件权限。', 'storage');
    }
}
/** Record that a call saw the session expire, so status can tell the user to paste again. */
export function markOwaSessionExpired(account, options = {}) {
    const doc = readDocument(account, options);
    if (!doc)
        return;
    doc.expiredAt = (options.now ?? (() => new Date()))().toISOString();
    writeDocument(doc, options);
}
/** Secret-free summary for UI and health checks. */
export function owaSessionStatus(account, options = {}) {
    let doc;
    try {
        doc = readDocument(account, options);
    }
    catch (error) {
        if (error instanceof OwaSessionError && error.code === 'session-corrupt')
            return { exists: true, valid: false, possiblyExpired: true, hasCanary: false, hasAuthorization: false };
        throw error;
    }
    if (!doc)
        return { exists: false, valid: false, possiblyExpired: false, hasCanary: false, hasAuthorization: false };
    const now = (options.now ?? (() => new Date()))().getTime();
    const ageMs = Math.max(0, now - Date.parse(doc.material.capturedAt));
    const status = {
        exists: true, valid: true, capturedAt: doc.material.capturedAt, ageMs,
        possiblyExpired: doc.expiredAt !== undefined || ageMs > (options.staleMs ?? OWA_SESSION_STALE_MS),
        hasCanary: Boolean(doc.material.headers['x-owa-canary']),
        hasAuthorization: Boolean(doc.material.headers.authorization),
        host: doc.material.host,
    };
    if (doc.expiredAt)
        status.expiredAt = doc.expiredAt;
    if (doc.material.anchorMailbox)
        status.anchorMailbox = doc.material.anchorMailbox;
    return status;
}
