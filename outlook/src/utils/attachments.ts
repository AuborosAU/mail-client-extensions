/**
 * Collection of the attachments of the selected email.
 *
 * Pure logic (no Office / DOM access): the Office.js calls are injected, see
 * `emailContent.ts` for the real implementation.
 */

import { isItemChangedError } from './emailItem';

export type AttachmentDetails = {
    id: string;
    name: string;
    // size in bytes, as reported by Outlook
    size: number;
    // 'file' | 'item' | 'cloud' (Office.MailboxEnums.AttachmentType)
    attachmentType: string;
    isInline?: boolean;
};

export type AttachmentContent = {
    content: string;
    // 'base64' for a file; 'eml' | 'icalendar' | 'url' for the other kinds
    format: string;
};

export type AttachmentReader = (attachmentId: string) => Promise<AttachmentContent>;

export type AttachmentIssueReason =
    | 'item' // attached email / calendar item: not supported
    | 'cloud' // link to a cloud file: not supported
    | 'unsupported_type'
    | 'unsupported_format'
    | 'read_failed';

export type AttachmentIssue = {
    name: string;
    reason: AttachmentIssueReason;
    // technical detail (error of Office.js) for 'read_failed'
    detail?: string;
};

export type CollectedAttachments = {
    // [filename, base64 content], the format of the `attachments` parameter of the routes
    attachments: [string, string][];
    // attachments that were not collected, with the reason
    issues: AttachmentIssue[];
    // set when the files were not read because they are too big; all files are skipped
    sizeExceeded: { totalBytes: number; limitBytes: number; names: string[] } | null;
};

const BYTES_PER_MB = 1024 * 1024;

const ATTACHMENT_TYPE_FILE = 'file';
const ATTACHMENT_TYPE_ITEM = 'item';
const ATTACHMENT_TYPE_CLOUD = 'cloud';
const CONTENT_FORMAT_BASE64 = 'base64';

/**
 * Read the file attachments (inline images included, they are file attachments
 * for Outlook) and report the ones that cannot be logged.
 *
 * @param details attachments of the email (item.attachments)
 * @param readContent reads the content of an attachment
 * @param limitMb maximum total size of the files, in MB. Above it no file is read.
 */
export async function collectAttachments(
    details: AttachmentDetails[],
    readContent: AttachmentReader,
    limitMb: number,
): Promise<CollectedAttachments> {
    const result: CollectedAttachments = { attachments: [], issues: [], sizeExceeded: null };
    const files: AttachmentDetails[] = [];

    for (const detail of details || []) {
        switch (detail.attachmentType) {
            case ATTACHMENT_TYPE_FILE:
                files.push(detail);
                break;
            case ATTACHMENT_TYPE_ITEM:
                result.issues.push({ name: detail.name, reason: 'item' });
                break;
            case ATTACHMENT_TYPE_CLOUD:
                result.issues.push({ name: detail.name, reason: 'cloud' });
                break;
            default:
                result.issues.push({ name: detail.name, reason: 'unsupported_type' });
        }
    }

    const totalBytes = files.reduce((sum, file) => sum + (file.size || 0), 0);
    const limitBytes = limitMb * BYTES_PER_MB;
    if (totalBytes > limitBytes) {
        result.sizeExceeded = { totalBytes, limitBytes, names: files.map((file) => file.name) };
        return result;
    }

    // One by one: a failing attachment must not hide the others and the
    // content of several big files is not held in memory at the same time.
    for (const file of files) {
        try {
            const content = await readContent(file.id);
            if (content.format !== CONTENT_FORMAT_BASE64) {
                result.issues.push({ name: file.name, reason: 'unsupported_format' });
            } else {
                result.attachments.push([file.name, content.content]);
            }
        } catch (error) {
            // not a problem of this attachment: the whole collection is void
            if (isItemChangedError(error)) throw error;
            result.issues.push({
                name: file.name,
                reason: 'read_failed',
                detail: error && error.message ? error.message : undefined,
            });
        }
    }
    return result;
}
