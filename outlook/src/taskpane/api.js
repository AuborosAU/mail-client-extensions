const api = {
    baseURL: localStorage.getItem('baseURL'),
    createLead: '/mail_plugin/lead/create',
    createPartner: '/mail_plugin/partner/create',
    createSaleOrder: '/mail_plugin/sale_order/create',
    createProject: '/mail_plugin/project/create',
    createTask: '/mail_plugin/task/create',
    createTicket: '/mail_plugin/ticket/create',
    enrichCompany: '/mail_plugin/partner/enrich_and_create_company',
    enrichAndCreate: '/mail_plugin/partner/enrich_and_create_company',
    enrichAndUpdate: '/mail_plugin/partner/enrich_and_update_company',
    getPartner: '/mail_plugin/partner/get',
    iapLeadEnrichment: 'https://iap-services.odoo.com/iap/mail_extension/enrich',
    logSingleMail: '/mail_plugin/log_mail_content',
    searchPartner: '/mail_plugin/partner/search',
    getTranslations: '/mail_plugin/get_translations',
    searchProject: '/mail_plugin/project/search',
    searchSaleOrder: '/mail_plugin/sale_order/search',

    // Authentication
    loginPage: '/web/login', // Should be the usual Odoo login page.
    authCodePage: '/mail_plugin/auth', // The page where to allow or deny access. You get an auth code.
    getAccessToken: '/mail_plugin/auth/access_token', // The address where to post to exchange an auth code for an access token.
    getOdooVersion: '/mail_plugin/auth/check_version',
    // Where the add-in files are served from (origin + path, no trailing slash).
    // A build with --env.DOMAIN fixes it; otherwise it is read from the page URL
    // (taskpane.html and dialog.html sit in the same folder), so one build works
    // on several servers and under any path.
    addInBaseURL: __DOMAIN__
        ? 'https://' + __DOMAIN__
        : window.location.origin + window.location.pathname.replace(/\/[^/]*$/, ''),
    outlookScope: 'outlook',
    outlookFriendlyName: 'Outlook',
};

export default api;
