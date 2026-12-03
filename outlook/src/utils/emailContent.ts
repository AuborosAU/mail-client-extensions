import { AttachmentContent, AttachmentDetails, collectAttachments, CollectedAttachments } from './attachments';

/**
 * Office.js access to the email selected in Outlook. Thin wrappers only: the
 * logic lives in the pure modules (attachments.ts, emailMessage.ts).
 */

export type EmailSender = {
    name: string;
    email: string;
};

export type CollectedEmail = {
    // full HTML body: the quoted earlier replies are NOT removed
    bodyHtml: string;
    subject: string;
    sender: EmailSender;
    collected: CollectedAttachments;
};

export function getBodyHtml(): Promise<string> {
    return new Promise((resolve, reject) => {
        Office.context.mailbox.item.body.getAsync(Office.CoercionType.Html, (result) => {
            if (result.status === Office.AsyncResultStatus.Failed) {
                reject(new Error(result.error && result.error.message));
            } else {
                resolve(result.value);
            }
        });
    });
}

export function getAttachmentDetails(): AttachmentDetails[] {
    const attachments = Office.context.mailbox.item.attachments || [];
    return attachments.map((attachment) => ({
        id: attachment.id,
        name: attachment.name,
        size: attachment.size,
        attachmentType: attachment.attachmentType,
        isInline: attachment.isInline,
    }));
}

export function readAttachmentContent(attachmentId: string): Promise<AttachmentContent> {
    return new Promise((resolve, reject) => {
        Office.context.mailbox.item.getAttachmentContentAsync(attachmentId, (result) => {
            if (result.status === Office.AsyncResultStatus.Failed) {
                reject(new Error(result.error && result.error.message));
            } else {
                resolve({ content: result.value.content, format: result.value.format });
            }
        });
    });
}

export function getSender(): EmailSender {
    const from = Office.context.mailbox.item.from;
    return { name: (from && from.displayName) || '', email: (from && from.emailAddress) || '' };
}

/**
 * Everything the sales flow sends to Odoo for the selected email: full body
 * and the file attachments.
 *
 * @param attachmentLimitMb maximum total size of the attachments (see saleConfig.ts)
 * @throws if the body of the email cannot be read
 */
export async function collectEmailForSales(attachmentLimitMb: number): Promise<CollectedEmail> {
    const bodyHtml = await getBodyHtml();
    const collected = await collectAttachments(getAttachmentDetails(), readAttachmentContent, attachmentLimitMb);
    return {
        bodyHtml,
        subject: Office.context.mailbox.item.subject,
        sender: getSender(),
        collected,
    };
}
