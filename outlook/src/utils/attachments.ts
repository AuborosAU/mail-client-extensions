/**
 * Attachments and inline images of the selected email, taken from its MIME
 * source (the .eml Outlook gives with `getAsFileAsync`, parsed by postal-mime).
 *
 * Pure logic (no Office / DOM access).
 *
 * - Inline images (`<img src="cid:...">`) are resolved to data URLs through the
 *   Content-ID of the MIME part, which is NOT the file name. The rest of the
 *   body is not touched: the quoted earlier replies stay.
 * - Size rules, applied separately: a file above `singleFileLimitMb` is skipped
 *   (the others are kept); if what remains is above `totalLimitMb` nothing is sent.
 */

import { escapeHtml } from './emailMessage';

// the parts of the postal-mime result the sales flow uses
export type MimeAttachment = {
    filename?: string | null;
    mimeType?: string | null;
    disposition?: string | null;
    // Content-ID header, usually with angle brackets: "<plan-123>"
    contentId?: string | null;
    content: ArrayBuffer;
};

export type ParsedEmail = {
    html?: string | null;
    text?: string | null;
    attachments: MimeAttachment[];
};

export type AttachmentIssueReason = 'too_big'; // a single file above the per-file limit

export type AttachmentIssue = {
    name: string;
    reason: AttachmentIssueReason;
    sizeBytes: number;
};

export type CollectedAttachments = {
    // [filename, base64 content], the format of the `attachments` parameter of the routes
    attachments: [string, string][];
    // files that were not collected, with the reason
    issues: AttachmentIssue[];
    // set when the files are too big all together; then no file is sent
    sizeExceeded: { totalBytes: number; limitBytes: number; names: string[] } | null;
};

export type SizeLimits = {
    singleFileLimitMb: number;
    totalLimitMb: number;
};

export type PreparedContent = {
    // body with the cid images resolved; the quoted replies are kept
    bodyHtml: string;
    collected: CollectedAttachments;
};

const BYTES_PER_MB = 1024 * 1024;
const BASE64_CHUNK = 0x8000; // 32 KB: String.fromCharCode(...) fails on very long arrays
// an svg could carry script and is not shown by Odoo as an image: it stays an attachment
const EMBEDDABLE_IMAGE = /^image\/(?!svg)[a-z0-9.+-]+$/i;
// elements whose content is text, not markup: "<img>" inside them is not an image
const RAW_TEXT_ELEMENTS = ['script', 'style', 'textarea', 'title', 'xmp', 'iframe', 'noembed', 'noframes'];
const WHITESPACE = /\s/;

export function arrayBufferToBase64(buffer: ArrayBuffer): string {
    const bytes = new Uint8Array(buffer);
    let binary = '';
    for (let i = 0; i < bytes.length; i += BASE64_CHUNK) {
        binary += String.fromCharCode.apply(null, bytes.subarray(i, i + BASE64_CHUNK));
    }
    return btoa(binary);
}

/**
 * "<Plan-123>", "plan-123" and a percent-encoded "plan%2D123" are the same id.
 */
export function normalizeContentId(contentId: string | null | undefined): string {
    let id = String(contentId || '').trim();
    if (id.startsWith('<') && id.endsWith('>')) id = id.slice(1, -1);
    try {
        id = decodeURIComponent(id);
    } catch (error) {
        // not percent-encoded after all: keep it as it is
    }
    return id.toLowerCase();
}

/**
 * Replace the value of the `src` attribute of the real <img> elements of the
 * HTML, when `resolve` gives a new value for it. Only that value changes; the
 * rest of the HTML is copied as it is (the quoted replies stay).
 *
 * A small tokenizer, not a regular expression: comments, CDATA, declarations and
 * the content of <script>, <style>... are skipped, attributes are read with their
 * quotes (so "data-src" is not "src" and a ">" inside a value does not end the
 * tag), and for a repeated attribute the first one counts, as in a browser.
 */
export function replaceImageSources(html: string, resolve: (src: string) => string | null): string {
    let output = '';
    let copied = 0; // html[0:copied] is already in `output`
    let i = 0;
    const length = html.length;

    const skipPast = (marker: string, from: number): number => {
        const end = html.indexOf(marker, from);
        return end === -1 ? length : end + marker.length;
    };

    while (i < length) {
        const open = html.indexOf('<', i);
        if (open === -1) break;
        if (html.startsWith('<!--', open)) {
            i = skipPast('-->', open + 4);
            continue;
        }
        if (html.startsWith('<![CDATA[', open)) {
            i = skipPast(']]>', open + 9);
            continue;
        }
        if (html[open + 1] === '!' || html[open + 1] === '?' || html[open + 1] === '/') {
            i = skipPast('>', open + 1);
            continue;
        }
        const nameMatch = /^<([a-zA-Z][^\s/>]*)/.exec(html.slice(open, open + 64));
        if (!nameMatch) {
            i = open + 1;
            continue;
        }
        const tagName = nameMatch[1].toLowerCase();

        // attributes
        let pos = open + nameMatch[0].length;
        let src: { start: number; end: number; quoted: string } | null = null;
        while (pos < length) {
            while (pos < length && (WHITESPACE.test(html[pos]) || html[pos] === '/')) pos++;
            if (pos >= length || html[pos] === '>') break;
            const nameStart = pos;
            while (pos < length && !WHITESPACE.test(html[pos]) && !'=/>'.includes(html[pos])) pos++;
            if (pos === nameStart) {
                pos++; // a stray "=" at the start of a name
                continue;
            }
            const attributeName = html.slice(nameStart, pos).toLowerCase();
            while (pos < length && WHITESPACE.test(html[pos])) pos++;
            let valueStart = pos;
            let valueEnd = pos;
            let quote = '';
            if (html[pos] === '=') {
                pos++;
                while (pos < length && WHITESPACE.test(html[pos])) pos++;
                if (html[pos] === '"' || html[pos] === "'") {
                    quote = html[pos];
                    valueStart = pos + 1;
                    const close = html.indexOf(quote, valueStart);
                    valueEnd = close === -1 ? length : close;
                    pos = close === -1 ? length : close + 1;
                } else {
                    valueStart = pos;
                    while (pos < length && !WHITESPACE.test(html[pos]) && html[pos] !== '>') pos++;
                    valueEnd = pos;
                }
                if (attributeName === 'src' && !src) src = { start: valueStart, end: valueEnd, quoted: quote };
            }
        }
        const tagEnd = pos < length ? pos + 1 : length; // after the ">"

        if (tagName === 'img' && src) {
            const replacement = resolve(html.slice(src.start, src.end));
            if (replacement !== null) {
                // an unquoted value gets quotes: the data URL is not safe without them
                const wrap = src.quoted ? '' : '"';
                output += html.slice(copied, src.start) + wrap + replacement + wrap;
                copied = src.end;
            }
        }
        i = tagEnd;
        if (RAW_TEXT_ELEMENTS.indexOf(tagName) !== -1) {
            const closing = new RegExp('</' + tagName + '[\\s/>]', 'i').exec(html.slice(i));
            i = closing ? i + closing.index : length;
        }
    }
    return output + html.slice(copied);
}

// Named character references the sender of an email can use in a cid: URL. A browser
// knows ~2200; these are the ones that can appear in an id (or in "cid:") and the
// five of XML. An unknown name is left as text, which is what a browser does too.
const NAMED_REFERENCES: { [name: string]: string } = {
    amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: '\u00a0',
    colon: ':', period: '.', comma: ',', semi: ';', sol: '/', bsol: '\\', lowbar: '_', UnderBar: '_',
    hyphen: '\u2010', dash: '\u2010', minus: '\u2212', plus: '+', equals: '=', num: '#', percnt: '%',
    commat: '@', excl: '!', quest: '?', lpar: '(', rpar: ')', lsqb: '[', rsqb: ']', lbrace: '{', rbrace: '}',
    dollar: '$', ast: '*', Tab: '\t', NewLine: '\n', verbar: '|', grave: '`', Hat: '^', tilde: '~',
};
// these four are also valid without the final ";" (legacy), except before "=" or a letter/digit in an attribute
const LEGACY_REFERENCES = ['amp', 'lt', 'gt', 'quot'];

function codePointToString(code: number): string {
    // 0, the surrogates and what is beyond Unicode become U+FFFD, as in HTML
    if (!code || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff)) return '\ufffd';
    if (code <= 0xffff) return String.fromCharCode(code);
    // surrogate pair (String.fromCodePoint is not in every web view that runs an add-in)
    const offset = code - 0x10000;
    return String.fromCharCode(0xd800 + (offset >> 10), 0xdc00 + (offset & 0x3ff));
}

/**
 * The value of an HTML attribute as the browser reads it: character references
 * decoded ("&#99;id:p&#x6C;an", "cid&colon;plan", "&amp;"), and the characters a
 * URL parser ignores removed (tabs and line breaks anywhere, spaces at the ends).
 */
export function decodeHtmlAttribute(value: string): string {
    const decoded = value.replace(
        /&(?:#([0-9]+);?|#[xX]([0-9a-fA-F]+);?|([a-zA-Z][a-zA-Z0-9]*)(;?))/g,
        (whole, decimal, hexadecimal, name, semicolon, offset) => {
            if (decimal !== undefined) return codePointToString(parseInt(decimal, 10));
            if (hexadecimal !== undefined) return codePointToString(parseInt(hexadecimal, 16));
            if (semicolon && Object.prototype.hasOwnProperty.call(NAMED_REFERENCES, name)) return NAMED_REFERENCES[name];
            if (!semicolon && LEGACY_REFERENCES.indexOf(name) !== -1) {
                const next = value.charAt(offset + whole.length);
                if (!/[=A-Za-z0-9]/.test(next)) return NAMED_REFERENCES[name];
            }
            return whole;
        },
    );
    return decoded.replace(/[\t\n\r]/g, '').replace(/^[\u0000-\u0020]+|[\u0000-\u0020]+$/g, '');
}

function fileName(attachment: MimeAttachment): string {
    return attachment.filename || 'attachment';
}

function bodyOf(email: ParsedEmail): string {
    if (email.html) return email.html;
    return `<div>${escapeHtml(email.text || '').replace(/\r?\n/g, '<br/>')}</div>`;
}

/**
 * Body with the images resolved, and the files to send.
 */
export function prepareEmailContent(email: ParsedEmail, limits: SizeLimits): PreparedContent {
    const singleLimitBytes = limits.singleFileLimitMb * BYTES_PER_MB;
    const totalLimitBytes = limits.totalLimitMb * BYTES_PER_MB;
    const collected: CollectedAttachments = { attachments: [], issues: [], sizeExceeded: null };
    const html = bodyOf(email);

    // 1. The per-file limit, for every part (embedded or attached)
    const usable: MimeAttachment[] = [];
    for (const attachment of email.attachments || []) {
        const size = attachment.content ? attachment.content.byteLength : 0;
        if (size > singleLimitBytes) {
            collected.issues.push({ name: fileName(attachment), reason: 'too_big', sizeBytes: size });
        } else {
            usable.push(attachment);
        }
    }

    // 2. The total limit, on what remains
    const totalBytes = usable.reduce((sum, attachment) => sum + attachment.content.byteLength, 0);
    if (totalBytes > totalLimitBytes) {
        collected.sizeExceeded = {
            totalBytes,
            limitBytes: totalLimitBytes,
            names: usable.map(fileName),
        };
        return { bodyHtml: html, collected };
    }

    // 3. Images referenced by the body go inline, the other parts are attachments
    const byContentId = new Map<string, MimeAttachment>();
    for (const attachment of usable) {
        const id = normalizeContentId(attachment.contentId);
        if (id && EMBEDDABLE_IMAGE.test(attachment.mimeType || '') && !byContentId.has(id)) {
            byContentId.set(id, attachment);
        }
    }
    const embedded = new Set<MimeAttachment>();
    const bodyHtml = replaceImageSources(html, (src) => {
        const match = /^cid:(.*)$/i.exec(decodeHtmlAttribute(src));
        if (!match) return null;
        const attachment = byContentId.get(normalizeContentId(match[1]));
        if (!attachment) return null;
        embedded.add(attachment);
        return `data:${attachment.mimeType};base64,${arrayBufferToBase64(attachment.content)}`;
    });
    for (const attachment of usable) {
        if (!embedded.has(attachment)) {
            collected.attachments.push([fileName(attachment), arrayBufferToBase64(attachment.content)]);
        }
    }
    return { bodyHtml, collected };
}
