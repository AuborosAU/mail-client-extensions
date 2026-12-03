/**
 * Build the HTML logged in the chatter for the sales flow.
 * Pure logic (no Office / DOM access).
 */

export function escapeHtml(text: string): string {
    return String(text)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

/**
 * The body of the email (the whole conversation, quoted replies included) with
 * a header line telling who sent it. The sender does not appear in the body of
 * the selected message itself. The server sanitizes the result.
 *
 * @param bodyHtml HTML body of the email
 * @param fromLabel already translated label, e.g. "From : jo@acme.test"
 */
export function buildMessageHtml(bodyHtml: string, fromLabel: string): string {
    return `<div>${escapeHtml(fromLabel)}</div>${bodyHtml || ''}`;
}
