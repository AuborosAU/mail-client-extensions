import { CollectedAttachments } from '../../../utils/attachments';
import { collectEmailForSales } from '../../../utils/emailContent';
import { ItemReference } from '../../../utils/emailItem';
import { buildMessageHtml } from '../../../utils/emailMessage';
import { _t } from '../../../utils/Translator';
import { ATTACHMENT_TOTAL_SIZE_LIMIT_MB } from './saleConfig';
import { SALE_TEXTS } from './saleTexts';

const BYTES_PER_MB = 1024 * 1024;

export type SalesEmail = {
    // the email everything below was read from: check it is still the selected one before sending
    reference: ItemReference;
    // HTML to log: full body with the quoted earlier replies
    message: string;
    subject: string;
    // [filename, base64 content]
    attachments: [string, string][];
    // texts for the user: what could not be logged
    warnings: string[];
};

/**
 * Translated texts of the attachments that were not collected.
 */
export function describeAttachmentProblems(collected: CollectedAttachments): string[] {
    const warnings = collected.issues.map((issue) => {
        switch (issue.reason) {
            case 'item':
                return _t(SALE_TEXTS.warnItem, { name: issue.name });
            case 'cloud':
                return _t(SALE_TEXTS.warnCloud, { name: issue.name });
            case 'unsupported_format':
                return _t(SALE_TEXTS.warnUnsupportedFormat, { name: issue.name });
            case 'read_failed':
                return _t(SALE_TEXTS.warnReadFailed, {
                    name: issue.name,
                    detail: issue.detail ? ` (${issue.detail})` : '',
                });
            default:
                return _t(SALE_TEXTS.warnUnsupportedType, { name: issue.name });
        }
    });
    if (collected.sizeExceeded) {
        warnings.push(
            _t(SALE_TEXTS.warnSizeExceeded, {
                size: (collected.sizeExceeded.totalBytes / BYTES_PER_MB).toFixed(1),
                limit: ATTACHMENT_TOTAL_SIZE_LIMIT_MB,
                names: collected.sizeExceeded.names.join(', '),
            }),
        );
    }
    return warnings;
}

/**
 * Read the selected email for the sales flow: complete body (the quoted earlier
 * replies are kept) and its file attachments.
 *
 * @throws if the body of the email cannot be read
 */
export async function prepareSalesEmail(): Promise<SalesEmail> {
    const email = await collectEmailForSales(ATTACHMENT_TOTAL_SIZE_LIMIT_MB);
    const sender = email.sender.name ? `${email.sender.name} <${email.sender.email}>` : email.sender.email;
    return {
        reference: email.reference,
        message: buildMessageHtml(email.bodyHtml, _t(SALE_TEXTS.fromLabel, { sender })),
        subject: email.subject,
        attachments: email.collected.attachments,
        warnings: describeAttachmentProblems(email.collected),
    };
}
