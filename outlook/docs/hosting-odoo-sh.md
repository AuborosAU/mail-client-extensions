# Hosting the add-in on Bayside's Odoo.sh

The add-in is a static site that ships **inside the Odoo module `sale_mail_plugin`**
(folder `static/addin/`). Nothing else is hosted. The AWS (S3 + CloudFront) plan
was discarded: no AWS resource was ever created.

Placeholders: `<staging-host>` and `<production-host>` are the Odoo.sh host names
of the two environments. They are not known yet (open decision).

## 1. How it is served

| What | URL | Served by | Cache-Control |
|---|---|---|---|
| Entry pages `taskpane.html`, `dialog.html` | `https://<host>/sale_mail_plugin/addin/taskpane.html` | route `AddinPages` of `sale_mail_plugin` (`controllers/addin.py`), reads `static/addin/` | `no-cache` + ETag (the browser asks every time, a 304 when unchanged) |
| Scripts `vendor.<hash>.js`, `taskpane.<hash>.js` | `https://<host>/sale_mail_plugin/static/addin/...` | Odoo static serving | `public, max-age=604800` (7 days) |
| Images `assets/*` | same folder | Odoo static serving | `public, max-age=604800` |

**Why this split.** Odoo 19 (`odoo/odoo/http.py`, `STATIC_CACHE` and
`Request._serve_static`) serves every file under `/<module>/static/` with
`max-age` of one week and ignores the query string: a `?unique=...` does not
change the header (checked on a local Odoo 19: the same `public, max-age=604800`
with and without a query). A static `taskpane.html` could therefore stay stale
for up to 7 days after a release, pointing at scripts that no longer exist.
So:

- the **scripts have a content hash in their name**: a cached page never runs the
  scripts of another release, and a changed script has a new URL;
- the **entry pages are served by a small route with `no-cache`**; they carry a
  `<base href="/sale_mail_plugin/static/addin/">`, so their relative script and
  image URLs still resolve to the static folder;
- the URL in the manifest (`.../sale_mail_plugin/addin/taskpane.html`) **never
  changes between releases**: the Microsoft 365 admin does not redeploy the
  manifest for a release. Only a manifest change (version, labels, permissions,
  origin) needs a new upload.

The route sends no `X-Frame-Options` and no CSP `frame-ancestors` (Outlook shows
the pane in an iframe). The header check is a server-side check, **not** a test in
Outlook: that the pane loads inside Outlook is verified only by the test steps in
`install-m365-admin.md`.

The add-in reads its own URL at runtime (`src/taskpane/api.js`), so the **same
files work on staging and on production**: the same commit moves from the staging
branch to production.

## 2. Two environments, two manifests

`npm run build:deploy` builds once and writes two manifests in `dist/`:

| | Staging | Production |
|---|---|---|
| File | `manifest.staging.xml` | `manifest.production.xml` |
| Add-in Id | `d8aa1ad7-f288-42e9-8a18-c1fe8fbdb0e0` | `c18154f7-202b-4359-b2d4-a66b7119a5dc` |
| Name | Odoo Sales for Bayside (staging) | Odoo Sales for Bayside |
| URLs | `https://<staging-host>/sale_mail_plugin/...` | `https://<production-host>/sale_mail_plugin/...` |

The two Ids differ on purpose: Microsoft 365 identifies an add-in by its Id, so
with one Id the staging manifest would replace the production one for the same
mailbox, and the tester could not keep both. Different Ids let the test mailbox
have both, and staging can be removed on its own.

**Are the Odoo.sh staging URLs stable?** Not verified. The Odoo 19 documentation
shows the build id inside the host name of staging and development builds
([Builds](https://www.odoo.com/documentation/19.0/administration/odoo_sh/getting_started/builds.html),
[Settings](https://www.odoo.com/documentation/19.0/administration/odoo_sh/getting_started/settings.html):
"for staging and development URLs, the change will only reflect after a rebuild"),
which suggests the host changes with a new build. A community answer (old, not
official) suggests a custom domain per staging branch as the stable option.
Before the staging manifest is deployed, check on Bayside's project whether the
staging host survives a rebuild; if not, use a custom domain on the staging
branch, or re-render and re-upload the staging manifest after each rebuild
(`--manifest-only` is enough). The production host is stable.

## 3. Publish a release

Needs Node 16.20.2 (`nvm use`). In the fork (`outlook/`):

```bash
npm ci
npm run build:deploy -- --staging-origin https://<staging-host> --production-origin https://<production-host>
npm run copy:module -- <path to>/sale_mail_plugin
```

- `build:deploy` produces `dist/`. Origins can also be set in
  `deploy/addin.config.json` (`origin`) or in `STAGING_ORIGIN` / `PRODUCTION_ORIGIN`.
- `copy:module` copies `dist/` into `sale_mail_plugin/static/addin/` **without
  `.map` files and without the manifests**. It keeps the files of the previous
  release (`--keep 1`, default) so a page cached by a client still finds its scripts, and
  deletes older ones. It lists the releases in `static/addin/releases.json`.
  It does not run git.

Then in the Odoo modules repository:

1. Review `git status`: `static/addin/` holds the new files.
2. Commit them on the feature branch and push to the **staging** branch (never
   straight to production). Odoo.sh builds it.
3. Test on staging (section 4 and `install-m365-admin.md`).
4. Merge to the production branch. No manifest upload is needed, unless the
   manifest itself changed.

Raise `VERSION` in `deploy/addin.config.json` only when the manifest changes.

## 4. Verify a release (server side, 2 minutes)

```bash
H=https://<host>
curl -sI $H/sale_mail_plugin/addin/taskpane.html | grep -i "HTTP/\|cache-control\|x-frame\|content-type"
#   expect 200, Cache-Control: no-cache, no X-Frame-Options, text/html
curl -sI $H/sale_mail_plugin/addin/dialog.html | grep -i "HTTP/\|cache-control"
curl -s  $H/sale_mail_plugin/addin/taskpane.html | grep -o '<base[^>]*>\|src="[^"]*"'
#   expect <base href="/sale_mail_plugin/static/addin/"> and vendor.<hash>.js, taskpane.<hash>.js
curl -sI $H/sale_mail_plugin/static/addin/assets/odoo-64.png | grep -i "HTTP/\|content-type"
curl -sI $H/sale_mail_plugin/static/addin/<script name from above> | grep -i "HTTP/\|content-type"
```

Then `npm run validate:deploy` (production manifest) and
`npm run validate:deploy:staging`; the two icon checks need the files to be
online, so they pass only after the release is deployed.

The local equivalent (crawl of the pages, scripts, images, the login redirect
URLs and the manifest URLs) was run against a local Odoo and an HTTPS stub:
26 requests, 0 failures. It does not replace the test in Outlook.

## 5. Roll back

Revert the release commit on the production branch (and on staging) and push.
Because the entry pages are `no-cache`, clients get the old pages on their next
open. The previous release's scripts were kept in the folder (`--keep 1`), and a
revert restores them in any case. No manifest change is needed.

## 6. Size and git

One release is 25 files, 5.75 MB on disk with the previous release's scripts
kept once (3.5 MB + 1.4 MB scripts, 1.1 MB images). What a release adds to git history
(compressed): `taskpane.<hash>.js` about 0.9 MB every release (the hash changes
with any code change); `vendor.<hash>.js` about 0.36 MB, only when dependencies
change; images about 0.6 MB, only when they change. So expect roughly 1 MB per
ordinary release and, with `--keep 1`, an extra 3.5 MB of working-tree files.
Source maps are not shipped; the scripts still end with a `sourceMappingURL`
comment, which only matters when browser dev tools are open.

## 7. Not verified

- That the pane loads in Outlook (new Outlook, classic Outlook on Microsoft 365,
  Outlook on the web): see the test steps in `install-m365-admin.md`.
- The Odoo.sh upload limit for a large request (the Odoo side accepts 128 MiB,
  `DEFAULT_MAX_CONTENT_LENGTH` in `odoo/odoo/http.py`; the proxy limit is unknown).
- Whether Odoo.sh adds headers of its own in front of Odoo.
- The stability of Odoo.sh staging host names (section 2).
