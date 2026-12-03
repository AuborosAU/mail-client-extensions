/**
 * Configuration of the sales section: the only place to change these values.
 */

// Maximum total size (MB) of the attachments logged with an email. Above it no
// attachment is sent (the email is still logged) and the user is warned.
// Outlook / Exchange accept messages up to 25 MB by default.
export const ATTACHMENT_TOTAL_SIZE_LIMIT_MB = 25;

// Number of orders loaded per page in the list of open orders
export const SALE_ORDERS_PAGE_SIZE = 5;

// Delay (ms) after the last keystroke before the order search starts
export const SALE_SEARCH_DEBOUNCE_MS = 400;
