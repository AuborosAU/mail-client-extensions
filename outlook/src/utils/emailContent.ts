import { AttachmentContent, AttachmentDetails, collectAttachments, CollectedAttachments } from './attachments';
import { createItemChangedError, isSameItem, ItemReference } from './emailItem';

/**
 * Office.js access to the email selected in Outlook. Thin wrappers only: the
 * logic lives in the pure modules (attachments.ts, emailMessage.ts, emailItem.ts).
 *
 * Every function that reads the email takes the item as a parameter: the sales
 * flow captures the selected item once and reads everything through it, never
 * through `Office.context.mailbox.item`, which follows the selection.
 */

export type EmailSender = {
    name: string;
    email: string;
};

export type CollectedEmail = {
    // the item everything below was read from
    reference: ItemReference;
    // full HTML body: the quoted earlier replies are NOT removed
    bodyHtml: string;
    subject: string;
    sender: EmailSender;
    collected: CollectedAttachments;
};

export function getBodyHtml(item: Office.MessageRead): Promise<string> {
    return new Promise((resolve, reject) => {
        item.body.getAsync(Office.CoercionType.Html, (result) => {
            if (result.status === Office.AsyncResultStatus.Failed) {
                reject(new Error(result.error && result.error.message));
            } else {
                resolve(result.value);
            }
        });
    });
}

export function getAttachmentDetails(item: Office.MessageRead): AttachmentDetails[] {
    const attachments = item.attachments || [];
    return attachments.map((attachment) => ({
        id: attachment.id,
        name: attachment.name,
        size: attachment.size,
        attachmentType: attachment.attachmentType,
        isInline: attachment.isInline,
    }));
}

export function readAttachmentContent(item: Office.MessageRead, attachmentId: string): Promise<AttachmentContent> {
    return new Promise((resolve, reject) => {
        item.getAttachmentContentAsync(attachmentId, (result) => {
            if (result.status === Office.AsyncResultStatus.Failed) {
                reject(new Error(result.error && result.error.message));
            } else {
                resolve({ content: result.value.content, format: result.value.format });
            }
        });
    });
}

export function getSender(item: Office.MessageRead): EmailSender {
    const from = item.from;
    return { name: (from && from.displayName) || '', email: (from && from.emailAddress) || '' };
}

/**
 * Is the captured item still the one selected in Outlook?
 */
export function isStillSelected(reference: ItemReference): boolean {
    return isSameItem(reference, Office.context.mailbox.item);
}

function assertStillSelected(reference: ItemReference): void {
    if (!isStillSelected(reference)) throw createItemChangedError();
}

/**
 * Everything the sales flow sends to Odoo for the selected email: full body
 * and the file attachments.
 *
 * The item is captured, and its subject, sender and attachment list read, before
 * the first `await`. Body and attachments are read through that item. If the
 * selection moves to another email at any point, nothing is returned.
 *
 * @param attachmentLimitMb maximum total size of the attachments (see saleConfig.ts)
 * @throws if the body of the email cannot be read, or an error for which
 *     `isItemChangedError` is true if the selected email changed
 */
export async function collectEmailForSales(attachmentLimitMb: number): Promise<CollectedEmail> {
    const item = Office.context.mailbox.item as Office.MessageRead;
    if (!item) throw new Error('No email is selected.');
    const reference: ItemReference = { item, itemId: item.itemId };
    const subject = item.subject;
    const sender = getSender(item);
    const attachmentDetails = getAttachmentDetails(item);

    const bodyHtml = await getBodyHtml(item);
    assertStillSelected(reference);

    const collected = await collectAttachments(
        attachmentDetails,
        async (attachmentId) => {
            assertStillSelected(reference);
            const content = await readAttachmentContent(item, attachmentId);
            assertStillSelected(reference);
            return content;
        },
        attachmentLimitMb,
    );
    assertStillSelected(reference);
    return { reference, bodyHtml, subject, sender, collected };
}
