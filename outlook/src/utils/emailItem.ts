/**
 * The email selected in Outlook can change at any moment: with the pane pinned,
 * the user can click another message while the body or an attachment of the
 * first one is still being read. The sales flow captures ONE item before it
 * awaits anything, reads everything through that item and checks, before each
 * step and before it sends, that the item is still the selected one.
 *
 * Pure logic (no Office / DOM access).
 */

// the item and its id, captured at the same moment
export type ItemReference = {
    item: any;
    // id of the message; not defined for an item that is not saved yet
    itemId?: string;
};

const ITEM_CHANGED_CODE = 'EMAIL_ITEM_CHANGED';

export function createItemChangedError(): Error {
    const error: any = new Error('The selected email changed while it was being read.');
    error.code = ITEM_CHANGED_CODE;
    return error;
}

export function isItemChangedError(error: any): boolean {
    return !!error && error.code === ITEM_CHANGED_CODE;
}

/**
 * Is `current` (what Outlook selects now) the item that was captured?
 * By id when the item has one, by identity otherwise.
 */
export function isSameItem(captured: ItemReference, current: any): boolean {
    if (!current) return false;
    if (captured.itemId) return current.itemId === captured.itemId;
    return current === captured.item;
}
