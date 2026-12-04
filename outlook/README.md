# Odoo Outlook add-in: Auboros fork (sales section)

Fork of the Odoo Outlook add-in (v1 client, Odoo 19.0 line) with an extra
**Sales** section. From an open email a user can create a draft quotation for
the sender's company (email and attachments logged in the chatter) or log the
email on an open quotation/order. It needs the Odoo module `sale_mail_plugin`
(routes `/mail_plugin/sale_order/create` and `/mail_plugin/sale_order/search`);
the section only appears when Odoo answers with `sale_orders` for the contact.

## Requirements

- **Node 16.20.2** (`.nvmrc`, `engines` in `package.json`). Node 18+ fails in
  webpack 4 / `source-map@0.7`. Use `nvm use`.
- `npm ci`

## Build

| Goal | Command |
|---|---|
| Local development (https://localhost:3000, `manifest.xml`) | `npm run dev-server` |
| **Deployable build** for a hosting URL | `npm run build:deploy -- https://addin.example.com` |
| Only re-render the manifest | `npm run build:deploy -- https://addin.example.com --manifest-only` |
| Validate the generated manifest (online service) | `npm run validate:deploy` |

`build:deploy` takes a bare HTTPS origin, runs the production webpack build
with that domain and writes `dist/` including a ready `dist/manifest.xml`
(placeholders replaced, XML checked, no `localhost` left). It uploads nothing.
`dist/` is a static site: hosting steps are in `docs/hosting-aws.md`.

Manifest values (add-in id, version, names, requirement set, permission) live
in `deploy/addin.config.json`; the structure is `manifest.template.xml`.
`manifest.xml` is only the development manifest for `localhost:3000`.
The add-in has its own id (`c18154f7-...`), so it can coexist with the standard
add-in. **Raise `VERSION` in `deploy/addin.config.json` for every manifest change.**

## Docs

- `docs/hosting-aws.md`: S3 + CloudFront, publishing a build, Odoo.sh test plan
- `docs/install-m365-admin.md`: central deployment, sideloading, update, removal

## Add a new section

1. **Backend**: in an Odoo module, override `_get_contact_data` of the
   `MailPluginController` (see `crm_mail_plugin`, `sale_mail_plugin`) to add a
   key to the contact data, only when the user may use the feature (the key
   being present is what shows the section).
2. **Model**: add a class in `src/classes/` with `fromJSON`, and an optional
   field in `src/classes/Partner.ts`.
3. **Parse**: in `Contact/ContactPage/ContactPage.tsx` map the new key to the
   partner, add an `isXInstalled()` check and render the section next to the
   others (and include it in `hideCollapseButton`).
4. **Section**: create `src/taskpane/components/SectionX/`. Use
   `SectionSales/` as the model: texts in one `*Texts.ts`, constants in one
   `*Config.ts`, requests in `*Requests.ts` (they use `src/utils/apiResponse.ts`,
   which separates result-level `{error: ...}` from JSON-RPC errors).
5. Add the Odoo routes with `auth='outlook'`, `type='jsonrpc'`, `cors='*'`.
6. Build with Node 16 and format with `npm run prettier`.

## Differences from upstream v1

- New Sales section (`SectionSales/`), `SaleOrder` class, `Partner.saleOrders`.
- Result-level errors (`{'error': msg}`) are shown to the user instead of being
  treated as success (`utils/apiResponse.ts`); JSON-RPC errors are kept.
- Email helpers (`emailMessage.ts`, `emailContent.ts`, `attachments.ts`):
  full body and attachments through Office.js (item/cloud attachments are skipped
  with a warning; total size limit in `saleConfig.ts`).
- Node 16 pinned, `package-lock.json` regenerated.
- Deployable manifest: template + config, own add-in id, permission **ReadItem**
  (upstream: ReadWriteItem; no write API is used), Mailbox requirement set 1.8
  (upstream 1.1/1.3), unused `FunctionFile` removed (its resource was never
  defined). `build:deploy` replaces the old `replaceDomain.sh` flow.

**Requirement set note**: `getAttachmentContentAsync` needs Mailbox 1.8, but the
Leads/Tasks "log email" button uses `getAsFileAsync` (Mailbox 1.14). On
clients with 1.8-1.13 that button can fail. Raise `MAILBOX_MIN_VERSION` to
`1.14` if that matters more than reaching older clients.

## Upgrading to Odoo 20.0

Odoo 20.0 uses the v2 add-in, which also has its sections hard-coded. The fork
is **rebuilt on the v2 code as part of that upgrade**: re-apply the Sales
section, the error handling, the manifest template and the deploy build on the
new base, and update the Odoo module routes if the `mail_plugin` helpers change.

---

# Upstream README

# Odoo for outlook

## General information about the plugin

The plugin allows integration with various Odoo apps and modules like CRM, project ...

The code is based on the [Office Addin API](https://docs.microsoft.com/en-us/office/dev/add-ins/) and 
[the react framework](https://reactjs.org/) with typescript.


## To be able to serve the add-in locally for development

- cd to the add-in sources directory
- `npm install`
- `npm run-script dev-server`

## To be able to use, test and debug the plugin with a linux OS

- cd to the add-in sources directory
- `npm install`
- open the `node_modules/office-addin-dev-certs/lib/verify.js` file
- inside the file, in the switch clause located in the `getVerifyCommand()` function add the following :

```bash
case "linux":
    return `[ -f /usr/local/share/ca-certificates/office-addin-dev-certs/${defaults.caCertificateFileName} ] && openssl x509 -in /usr/local/share/ca-certificates/office-addin-dev-certs/${defaults.caCertificateFileName} -checkend 86400 -noout`;
```

- open the `node_modules/office-addin-dev-certs/lib/install.js` file
- inside the file, in the switch clause add the following:

```bash
case "linux":
   return `sudo cp ${caCertificatePath} /usr/local/share/ca-certificates && sudo /usr/sbin/update-ca-certificates`;
```

## To be able to serve the add-in

- cd to the addin-in sources directory
- `npm install`
- `npm run-script build  -- --env.DOMAIN=127.0.0.1:8080` (replace `127.0.0.1:8080` with the actual domain)
- serve the dist folder

## To add the add-in in outlook for the web

- Open any email
- Click the three dot in the upper right corner of the mail
- Click "Get add-ins"
- Select "My add-ins"
- Click the link "Add a custom add-in"
- Select "Add from URL"
- Paste the URL to the manifest.xml. E.g. https://download.odoo.com/plugins/outlook/manifest.xml

## To pin the add-in

- Click the cog in the upper right corner of the pain window
- Select "View all Outlook settings"
- Click "Mail" > "Customize actions"
- Under the section "Message surface", check "Odoo for Outlook".

## Technical remarks

### About translations
The plugin relies on the Odoo database to fetch translations. These translations are fetched during the login process 
and then cashed and updated at the plugin's initialization if necessary.

Translations are provided in the `translations_outlook.xml` file located in each of the plugin modules

For more details about translations see: https://github.com/odoo/mail-client-extensions/blob/master/outlook/src/utils/Translator.ts

### Prettier
Before committing, please run prettier to automatically format your code
> `npm run-script prettier`

### Deploy on Github Page
Github provides a service to host static website. It can be used to serve the files of
the add-in and so to serve the add-in for testing.

First build the add-in
> `npm run-script build`

Then replace the default domain (localhost) of the add-in by the domain of your Github Page
> `./replaceDomain.sh <domain>`

Then publish it
> `npm run-script deploy -- -r <repository> -b <branch>`
