/**
 * Message displayed inside the sales section (result of an action).
 */
export type Notice = {
    type: 'success' | 'warning' | 'error';
    text: string;
    // link opening the record in Odoo
    link?: { url: string; label: string };
    // what could not be logged (attachments), shown as a list
    warnings?: string[];
};
