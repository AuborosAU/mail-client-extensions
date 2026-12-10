import PostalMime from 'postal-mime';
import { CollectedAttachments, prepareEmailContent, SizeLimits } from './attachments';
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

/**
 * The whole message as MIME (.eml), base64 encoded, read through the item.
 */
export function getEmlBase64(item: Office.MessageRead): Promise<string> {
    return new Promise((resolve, reject) => {
        item.getAsFileAsync((result) => {
            if (result.status === Office.AsyncResultStatus.Failed || !result.value) {
                reject(new Error(result.error && result.error.message));
            } else {
                resolve(result.value);
            }
        });
    });
}

function base64ToBuffer(base64: string): ArrayBuffer {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return bytes.buffer;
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
 * Everything the sales flow sends to Odoo for the selected email: full body (the
 * quoted replies are kept, the cid images are resolved) and the file attachments.
 *
 * The item is captured, and its subject and sender read, before the first
 * `await`. The whole message is read once, through that item. If the selection
 * moves to another email at any point, nothing is returned.
 *
 * @param limits per-file and total size limits of the attachments (see saleConfig.ts)
 * @throws if the message cannot be read, or an error for which `isItemChangedError`
 *     is true if the selected email changed
 */
export async function collectEmailForSales(limits: SizeLimits): Promise<CollectedEmail> {
    const item = Office.context.mailbox.item as Office.MessageRead;
    if (!item) throw new Error('No email is selected.');
    const reference: ItemReference = { item, itemId: item.itemId };
    const subject = item.subject;
    const sender = getSender(item);

    const eml = await getEmlBase64(item);
    assertStillSelected(reference);
    const parsed = await new PostalMime().parse(base64ToBuffer(eml));
    assertStillSelected(reference);

    const { bodyHtml, collected } = prepareEmailContent(parsed, limits);
    return { reference, bodyHtml, subject, sender, collected };
}
