# Installing the add-in (Microsoft 365 administrator guide)

Add-in: **Odoo Sales for Bayside** (id `c18154f7-202b-4359-b2d4-a66b7119a5dc`).
You receive a `manifest.xml` (a file or a URL on the hosting domain). The
add-in files are hosted by Auboros; only the manifest is deployed in Microsoft 365.

**What it needs**: Outlook with Mailbox requirement set 1.8 (current Outlook on
the web, new Outlook for Windows, Outlook on Mac, Microsoft 365 desktop builds
of the last years). Permission requested: **Read item** (the add-in reads the
open email and its attachments; it cannot change or send mail). It calls only
the customer's own Odoo server, which the user enters at the first login.

## Replace or coexist with the standard Odoo add-in?

The add-in has its **own id**, so it is a different add-in from the standard
"Odoo for Outlook" and does not overwrite it.

| | Standard add-in left deployed | Standard add-in removed for those users |
|---|---|---|
| User sees | Two buttons in the ribbon (group "Odoo for Outlook" and group "Odoo Sales"), two panes, two separate logins | One button, "Open Odoo Sales" |
| Sales section | Only in the new pane | Yes |
| Contact, CRM and task sections | In both | In the new pane (shown when the matching Odoo modules are installed) |
| Risk | Users log the same email twice from two panes | None |

Recommendation: **replace** for the customer-service users (remove the standard
add-in from the same users once the new one works), to avoid two panes. This is
a decision for Bayside; both options work technically.

## A. Central deployment (production)

1. Open the **Microsoft 365 admin center** (admin.microsoft.com) as a Global
   Administrator (or an Exchange/Application administrator).
2. **Settings > Integrated apps > Upload custom apps**.
3. App type: **Office Add-in**. Choose **Provide link to manifest file**
   (the manifest URL) or **Upload manifest file (.xml) from device**. Select
   **Validate**.
4. **Choose who has access**: *Specific users/groups* (recommended: a group of the
   customer-service team for the pilot) or *Everyone*.
5. Review the permissions (Read item) and accept, then **Deploy**.
6. Wait. The add-in can take **up to 24 hours** to appear. Users restart
   Outlook; in Outlook on the web, reload. The button appears when a **message
   is open** (reading pane or own window), under the ribbon "Odoo Sales".

Pinning (optional): the user opens the cog > *View all Outlook settings* >
*Mail* > *Customize actions* > *Message surface* and ticks "Open Odoo Sales".

First use: the user opens an email, opens the pane, enters the Odoo URL
(e.g. `https://bayside.odoo.com`) and logs in; the add-in saves the key.

## B. Sideloading for testing (one user, no admin deployment)

**Outlook on the web**
1. Open any email > **...** (More actions) > **Get Add-ins** (or open
   `https://aka.ms/olksideload`).
2. **My add-ins** > **Custom add-ins** > **Add a custom add-in** >
   **Add from URL** (manifest URL) or **Add from file**.
3. Accept the warning. Reopen an email.

**Outlook desktop (Windows)**
1. Open the Home ribbon > **Get Add-ins** (or `https://aka.ms/olksideload`
   in the browser with the same account; sideloaded add-ins roam to desktop).
2. **My add-ins** > **Custom add-ins** > **Add a custom add-in** > **Add from file**
   and select `manifest.xml`.
3. Restart Outlook.

Sideloading may be blocked by tenant policy ("custom add-ins" under user
settings in the Exchange admin center); in that case use method A.

## C. Update

- **Only hosted files changed** (JS, CSS, HTML): nothing to do for the admin;
  users get it after reopening the pane (and a refresh in the browser).
- **Manifest changed** (new `Version`): *Integrated apps*, select the add-in,
  **Update add-in**, upload the new manifest. Propagation can take up to 24 hours.
  Sideloaded copies: remove and add again.

## D. Remove

- Central: *Integrated apps*, select the add-in, **Remove**. It disappears for
  users within a few hours.
- Sideloaded: **Get Add-ins > My add-ins > Custom add-ins**, **...** next to the
  add-in > **Remove**.
- Removing the add-in does not delete anything in Odoo: quotations and logged
  emails stay. Each user's Odoo API key stays valid; revoke it in Odoo
  (*Preferences > Account Security > API Keys*) if needed.

## Troubleshooting

- Button missing: a message must be open (not the list), the add-in must be
  assigned to the user, and the client must support requirement set 1.8.
- Blank pane: the hosting domain is unreachable or blocks iframes; open the
  taskpane URL in a browser to check.
- "Odoo URL not valid": the server must have the Odoo `mail_plugin` module
  installed and be reachable over HTTPS from the user's device.
