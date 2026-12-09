# Installing the add-in (Microsoft 365 administrator guide)

Add-in: **Odoo Sales for Bayside**. Administrator: Dane Bannah (Integrate IT).
Hosting: the files are served by Bayside's own Odoo (see `hosting-odoo-sh.md`);
Microsoft 365 only holds the manifest.

You receive two manifest **files** (they are not published at a URL):

| File | Add-in | Use |
|---|---|---|
| `manifest.staging.xml` | "Odoo Sales for Bayside (staging)", Id `d8aa1ad7-...` | tests against the staging Odoo |
| `manifest.production.xml` | "Odoo Sales for Bayside", Id `c18154f7-...` | production |

**What it needs**: Outlook with Mailbox requirement set **1.14**. Permission:
**Read item** (reads the open email and its attachments; cannot change or send
mail). The add-in calls only the Bayside Odoo server (the user enters its URL at
the first login).

## Who can use it

| Client | Supported |
|---|---|
| Outlook on the web | **Yes: the main client of the 11 staff (Business Basic)** |
| New Outlook (Windows) | Yes (test) |
| Classic Outlook on Microsoft 365 (desktop) | Yes (test) |
| Outlook mobile | **No.** The manifest declares no mobile form factor; the add-in does not appear there |

The 11 staff are on Microsoft 365 **Business Basic**: Outlook on the web and
mobile only, no desktop apps. They use the add-in in the web. They cannot create a
quotation from an email on the phone. The desktop clients are tested on a mailbox
that has a desktop licence.

## Standard Odoo add-in: not replaced, remove it per user

The add-in has its own Id, so it **coexists** with the standard "Odoo for
Outlook". The standard one was **not** deployed centrally: each user added it
themselves, so you cannot remove it from the admin center. **Each user must
remove it themselves** (below).

Until a user does, they see **two buttons** in the ribbon ("Odoo for Outlook"
and "Odoo Sales") and two panes, each with its own login. Risk: the same email
is logged twice, once from each pane, and the standard pane has no quotation
section, so staff may use the wrong one. Ask each user to remove the standard
add-in right after the new one works for them.

Remove the standard add-in (each user), Outlook on the web: open an email, **...**
(More actions) > **Get Add-ins** > **My add-ins** > find **Odoo for Outlook** >
**...** > **Remove**. Desktop: same page (Home > **Get Add-ins** > **My add-ins**).
Check that the "Odoo for Outlook" group is gone from the ribbon.

## A. Central deployment (Integrated apps)

Do it in two stages.

**Stage 1: staging, one test mailbox**
1. Microsoft 365 admin center > **Settings** > **Integrated apps** >
   **Upload custom apps**.
2. App type **Office Add-in**; **Upload manifest file (.xml) from device**:
   `manifest.staging.xml`; **Validate**.
3. **Choose who has access**: *Specific users/groups*: **only the test mailbox**.
4. Review permissions (Read item), **Deploy**. It can take up to 24 hours to appear.
5. Run the tests below.

**Stage 2: production, one test mailbox, then everyone**
1. Same steps with `manifest.production.xml`, assigned first to the **same ONE
   test mailbox**. Run a short check (open pane, log in, create one quotation).
2. When it is fine, change the assignment to **everyone** (or the sales staff
   group). Update the assignment at *Integrated apps* > the add-in > **Edit users**.
3. Remove the staging add-in from the test mailbox when staging tests are over
   (section D).

First use by a user: open an email, open the pane (ribbon button "Open Odoo
Sales"), enter the Odoo URL (e.g. `https://<production-host>`), log in, allow
access. The add-in stores an API key for that user in the browser.

## B. Sideloading for tests (one user, no admin deployment)

**Outlook on the web**: open an email > **...** > **Get Add-ins** >
**My add-ins** > **Custom add-ins** > **Add a custom add-in** > **Add from file**
> choose the manifest.

**Outlook desktop (new Outlook or classic)**: Home > **Get Add-ins** > **My
add-ins** > **Custom add-ins** > **Add a custom add-in** > **Add from file**.
Restart Outlook.

Tenant policy can block custom add-ins; then use method A.

## C. Update

- **Release of the add-in (scripts, pages, images)**: nothing to do. The pages are
  served without cache and the scripts have new names. Users get it when they
  reopen the pane (reload in the web).
- **Manifest changed** (new `VERSION` in `deploy/addin.config.json`): *Integrated
  apps* > the add-in > **Update add-in** > upload the new manifest file. Up to
  24 hours. Sideloaded copies: remove and add again.

## D. Remove

- Central: *Integrated apps* > the add-in > **Remove**.
- Sideloaded: **Get Add-ins** > **My add-ins** > **Custom add-ins** > **...** >
  **Remove**.
- Nothing is deleted in Odoo (quotations and logged emails stay). Revoke the
  user's API key in Odoo (*Preferences > Account Security > API Keys*) if needed.

## E. Tests (staging first)

Run in this order, on the test mailbox, in **Outlook on the web**, then **new
Outlook**, then **classic Outlook on Microsoft 365**. Record the result per
client. (This is where it is first checked that the pane loads inside Outlook.)

1. Open an email, click **Open Odoo Sales**. The pane loads (login screen the
   first time). If it stays blank, note the client and send the browser console
   output.
2. Log in: the login dialog opens, Odoo asks to allow access, the dialog closes
   and the pane shows the sender.
3. Sender **not saved** in Odoo: the sales section says "Save Contact to create
   new quotations." Save the contact; the pane refreshes and the **New
   quotation** button appears.
4. Click **New quotation**: a draft quotation is created for the sender contact;
   a green message with the quotation name and a link appears; the chatter holds
   the email and its attachments.
5. **Log email here** on an open quotation: the email is logged in its chatter.
6. A customer with a manual credit block: the creation is refused and the pane
   shows the Odoo message.

### Large attachment test (staging, 20 MB)

The add-in accepts files up to 25 MB each and up to 40 MB of attachments in total. Odoo accepts requests up
to 128 MiB (`DEFAULT_MAX_CONTENT_LENGTH` in `odoo/odoo/http.py`), but the
**Odoo.sh upload limit is NOT verified**: this test checks it.

1. Create a test file of 20 MB (Windows: `fsutil file createnew test-20mb.bin 20000000`).
   Make it a bit smaller if Outlook turns it into a OneDrive link (then choose
   "Attach as a copy"): a link is skipped by the add-in on purpose.
2. Send an email with this file from another mailbox to the test mailbox. Open it
   in Outlook on the web.
3. Open the pane for a saved sender, click **New quotation**. Wait (the file is
   read and sent as one request).
4. Expected: the quotation is created and `test-20mb.bin` is in its chatter.
   Download it and compare the size and hash (`certutil -hashfile test-20mb.bin SHA256`).
5. If the pane shows an error or hangs, write down the exact message and the time
   (HTTP 413 means a proxy limit; a timeout means a time limit). Do not raise any
   limit before the result is known.
6. Repeat with **a 20 MB file and a 10 MB file**: expected, both are in the chatter.
7. Repeat with **three files of 15 MB** (45 MB): expected, the quotation is created,
   the email is logged **without any attachment**, and a warning gives the total
   size, the 40 MB limit and the file names.
8. Repeat with **one file of 26 MB and a small file**: expected, only the small file
   is logged and a warning names the big one (25 MB per file).
9. Embedded images: send an email with a plan pasted in the body (not attached).
   Expected: the image shows in the chatter of the new quotation and of **Log email
   here**.
10. Repeat steps 3-4 with **Log email here** on an open quotation.

## Troubleshooting

- Button missing: a message must be open (not the list), the add-in must be
  assigned to the user, and the client must support requirement set 1.14.
  Not on mobile.
- Blank pane: the URL `https://<host>/sale_mail_plugin/addin/taskpane.html` must
  open in a normal browser tab (the login screen appears). If it is a 404, the
  release was not deployed to that environment.
- "Odoo URL not valid": the server must have the Odoo `mail_plugin` module
  installed and be reachable over HTTPS from the user's device.

## Security note

The add-in runs on the Odoo origin (it is served by Odoo). That means:

- Its JavaScript runs in the same browser origin as Odoo: it shares `localStorage`
  with the Odoo web client and can send requests to any Odoo URL with the user's
  session cookie (the session cookie itself is HttpOnly: it cannot be read, but it is
  sent). A flaw in the add-in code would therefore have the reach of the logged-in
  Odoo user. The code is Odoo's open-source add-in plus the Auboros sales section, built
  from a reviewed repository; releases go through the staging branch first.
- What it stores in the browser: `baseURL` (the Odoo address), `odooConnectionToken`
  (an API key of the user, scope `odoo.plugin.outlook`, revocable in Odoo),
  translations and a cache of company data.
- What it reads in Outlook: the open email (sender, subject, body, attachments).
  Permission "Read item": no other mail, no sending.
- Scripts and styles loaded from Microsoft: `office.js` (`appsforoffice.microsoft.com`)
  and a Fabric stylesheet (`static2.sharepointonline.com`). `office.js` runs on
  the Odoo origin too.
- Before the user logs in, for a sender that is not found, the add-in sends the
  sender's email address, its domain and an Outlook identity token to Odoo's
  enrichment service (`iap-services.odoo.com`). This is part of the upstream add-in.
- **No secrets in the bundle**: a search of the source and of the built script found no
  keys, tokens, passwords or private keys, and the build contains no server name (the
  add-in reads its own URL at runtime). The pattern search is not a full audit of the
  third-party libraries in the bundle.
