# Odoo Outlook add-in: Auboros fork (sales section)

Fork of the Odoo Outlook add-in (v1 client, Odoo 19.0 line) with an extra
**Sales** section. From an open email a user can create a draft quotation for
the sender (email and attachments logged in the chatter) or log the email on an
open quotation/order. It needs the Odoo module `sale_mail_plugin` (routes
`/mail_plugin/sale_order/create` and `/mail_plugin/sale_order/search`); the section
only appears when Odoo answers with `sale_orders` for the contact.

Supported clients: new Outlook, classic Outlook on Microsoft 365, Outlook on the
web. **Mobile is not supported** (the manifest declares no mobile form factor and
the build fails if it ever does). Mailbox requirement set **1.14**.

## Requirements

- **Node 16.20.2** (`.nvmrc`, `engines` in `package.json`). Node 18+ fails in
  webpack 4 / `source-map@0.7`. Use `nvm use`.
- `npm ci`

## Build

| Goal | Command |
|---|---|
| Local development (https://localhost:3000, `manifest.xml`) | `npm run dev-server` |
| **Deployable build + both manifests** | `npm run build:deploy -- --staging-origin https://<staging-host> --production-origin https://<production-host>` |
| Only re-render the manifests | same, plus `--manifest-only` |
| Copy the build into the Odoo module | `npm run copy:module -- <path to>/sale_mail_plugin` |
| Validate a manifest (online service) | `npm run validate:deploy` / `npm run validate:deploy:staging` |

`build:deploy` builds **once** and writes `dist/` plus `dist/manifest.staging.xml`
and `dist/manifest.production.xml` (placeholders replaced, XML checked, no
`localhost`, no mobile declaration). It uploads nothing. The bundle reads its own
URL at runtime, so the same files work on both servers and under any path.

- Manifest values (version, names, requirement set, permission, paths, the Id and
  name of each environment) live in `deploy/addin.config.json`; the structure is
  `manifest.template.xml`. `manifest.xml` is only the development manifest.
- The two environments have **different add-in Ids** so staging and production can
  be installed side by side and removed independently.
- **Raise `VERSION` in `deploy/addin.config.json` whenever a manifest changes**
  (not needed for a release that changes only the add-in files).

### Where the files are served from

Bayside serves the add-in from its Odoo.sh, inside the module `sale_mail_plugin`
(`static/addin/`). Scripts have a content hash in their name; the entry pages
(`taskpane.html`, `dialog.html`) are served by a no-cache route of the module, because
Odoo caches static files for 7 days. Details, release steps and rollback:
`docs/hosting-odoo-sh.md`.

### Paths

The base path is not hard-coded. What carries it:
- `src/taskpane/api.js`: `addInBaseURL` is `https://` + `__DOMAIN__` when a build sets
  `--env.DOMAIN`, otherwise the origin and folder of the current page (used for the
  login redirect `.../taskpane.html` and the dialog `.../dialog.html`). For a deployment at the
  root of a domain the result is the same as before.
- `webpack.config.js`: `--env.STATIC_PATH=/some/path` adds `<base href>` to
  `taskpane.html`, so scripts and `assets/...` load from there (the images in the
  code are relative URLs). Without it, nothing changes.
- `deploy/addin.config.json`: `paths.entry` and `paths.static`, used for the manifest URLs.

## Docs

- `docs/hosting-odoo-sh.md`: serving from Odoo.sh, caching, two environments, publish, verify, roll back
- `docs/install-m365-admin.md`: central deployment, sideloading, update, removal, tests, security note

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
  The quotation is addressed to the sender contact (decided in the Odoo module).
- Result-level errors (`{'error': msg}`) are shown to the user instead of being
  treated as success (`utils/apiResponse.ts`); JSON-RPC errors are kept.
- Email helpers (`emailMessage.ts`, `emailContent.ts`, `attachments.ts`):
  the Sales flow reads the message once as MIME (`getAsFileAsync` + postal-mime),
  keeps the full body and resolves `<img src="cid:...">` to data URLs through the
  Content-ID (not the file name). Limits (`saleConfig.ts`): 25 MB per file (a bigger
  file is skipped, the others are sent) and 40 MB in total (above it no attachment is
  sent); the user is warned. Same as Leads/Tasks `Logger.tsx` (was 10 MB per file).
- Node 16 pinned, `package-lock.json` regenerated.
- Deployable build: manifest template + config, two environments, permission
  **ReadItem** (upstream: ReadWriteItem; no write API is used), Mailbox requirement
  set **1.14** (upstream 1.1/1.3; `getAsFileAsync` of the Leads/Tasks log button
  needs 1.14), unused `FunctionFile` removed (its resource was never defined).
  `build:deploy` replaces the old `replaceDomain.sh` flow.
- Hashed script file names (`[contenthash]`), `taskpane.css` bundled with the script,
  `dialog.html` without scripts (it only redirects), runtime base URL (see Paths).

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
