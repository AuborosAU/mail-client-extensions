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
const CID_IMAGE = /(<img\b[^>]*?\bsrc\s*=\s*)(["'])cid:([^"']*)\2/gi;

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
    const bodyHtml = html.replace(CID_IMAGE, (whole, start, quote, cid) => {
        const attachment = byContentId.get(normalizeContentId(cid));
        if (!attachment) return whole;
        embedded.add(attachment);
        return `${start}${quote}data:${attachment.mimeType};base64,${arrayBufferToBase64(attachment.content)}${quote}`;
    });
    for (const attachment of usable) {
        if (!embedded.has(attachment)) {
            collected.attachments.push([fileName(attachment), arrayBufferToBase64(attachment.content)]);
        }
    }
    return { bodyHtml, collected };
}
