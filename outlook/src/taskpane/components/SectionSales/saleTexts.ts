/**
 * Every text of the sales section, English source strings. They go through _t()
 * where they are displayed, so adding them to the Odoo translation files
 * (translations_outlook.xml of sale_mail_plugin) is enough to translate them.
 */
export const SALE_TEXTS = {
    title: 'Quotations & Orders',
    titleCount: 'Quotations & Orders (%(count)s)',
    newQuotation: 'New quotation',
    creating: 'Creating the quotation...',
    msgNoPartner: 'Save Contact to create new quotations.',
    msgNoPartnerNoAccess: 'The Contact needs to exist to create a quotation.',
    msgNoRecord: 'No open quotation or order found for this customer.',
    msgNoResult: 'No open quotation or order matches your search.',
    searchPlaceholder: 'Search by quotation number',
    loadMore: 'Load more',
    logEmail: 'Log Email Into Quotation',
    logged: 'Logged',
    openOrder: 'Open %(name)s',
    created: 'Quotation %(name)s created and the email logged.',
    open: 'Open it in Odoo',
    emailLogged: 'The email was logged on %(name)s.',
    cannotReadEmail: 'The email could not be read: %(error)s',
    emailChanged: 'The selected email changed while it was being read. Nothing was sent: select the email again and retry.',
    genericError: 'Something went wrong. Please try again.',
    warnItem: 'The attached email or item "%(name)s" was not logged (only files are supported).',
    warnCloud: 'The cloud attachment "%(name)s" was not logged (only files are supported).',
    warnUnsupportedType: 'The attachment "%(name)s" has an unsupported type and was not logged.',
    warnUnsupportedFormat: 'The attachment "%(name)s" could not be converted and was not logged.',
    warnReadFailed: 'The attachment "%(name)s" could not be read and was not logged%(detail)s.',
    warnSizeExceeded:
        'No attachment was logged: their total size (%(size)s MB) is above the limit of %(limit)s MB. Attachments: %(names)s.',
    fromLabel: 'From : %(sender)s',
};
