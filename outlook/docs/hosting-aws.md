# Hosting the add-in on AWS (S3 + CloudFront)

Document only. Nothing here has been run, and no AWS resource exists yet.
Replace `addin.example.com` with the real hosting domain (open decision) and
`BUCKET` with the bucket name.

The add-in is a static site (`dist/`). Outlook loads `taskpane.html` in an
iframe and reads `manifest.xml`. Odoo never calls the add-in host: the add-in
calls Odoo (CORS is already open on the `mail_plugin` routes, `cors='*'`).
So **no CORS configuration is needed on the add-in host.**

## 1. Build

```bash
nvm use 16.20.2            # Node 16 is required
cd outlook
npm ci
npm run build:deploy -- https://addin.example.com
```

The base URL must be a bare HTTPS origin (no path). The add-in builds its
login redirect as `https://<host>/taskpane.html`, so it must be served from
the root of the domain.

## 2. One-time setup

1. **Bucket**: private, "Block all public access" on, versioning on (rollback),
   default encryption on.
2. **Certificate**: ACM public certificate for `addin.example.com`, requested in
   **us-east-1** (CloudFront requirement), DNS-validated.
3. **CloudFront distribution**
   - Origin: the S3 bucket with **Origin Access Control** (OAC); apply the bucket
     policy CloudFront proposes.
   - Default root object: `taskpane.html` (optional).
   - Viewer protocol policy: **Redirect HTTP to HTTPS**.
   - Alternate domain name: `addin.example.com` + the ACM certificate.
   - Minimum TLS: TLSv1.2_2021.
   - Compression on.
4. **DNS**: CNAME/alias `addin.example.com` to the distribution domain.
5. **Response headers policy** (optional hardening): HSTS and
   `X-Content-Type-Options: nosniff`.
   **Do not** set `X-Frame-Options: DENY/SAMEORIGIN` or a CSP `frame-ancestors`
   that excludes Outlook: Outlook embeds the pane in an iframe and it would
   stay blank.
6. **Content types**: `aws s3 sync` guesses them from the extension. Check that
   `manifest.xml` is served as `application/xml` and `.js` as
   `text/javascript` (see the check at the end).

## 3. Cache headers

File names are not content-hashed (`taskpane.js`, `vendor.js`), so a long cache
would keep users on an old build.

| Files | Cache-Control |
|---|---|
| `manifest.xml`, `*.html` | `no-cache, must-revalidate` |
| `*.js`, `*.css`, `*.map` | `no-cache, must-revalidate` (cheap: CloudFront revalidates with ETag) |
| `assets/*` (images) | `public, max-age=86400` |

## 4. Publish a build (first time and every update)

```bash
# 1. build (see section 1), then:
aws s3 sync dist/ s3://BUCKET/ --delete \
  --exclude "assets/*" \
  --cache-control "no-cache, must-revalidate"

aws s3 sync dist/assets/ s3://BUCKET/assets/ --delete \
  --cache-control "public, max-age=86400"

# 2. make CloudFront drop its copies
aws cloudfront create-invalidation --distribution-id DISTRIBUTION_ID --paths "/*"
```

If the manifest changed (new version, labels, permissions) the Microsoft 365
admin must also re-upload it; see `install-m365-admin.md`. Changes that only
touch the hosted files (JS, CSS, HTML) reach users without any admin action
after they reopen the pane.

**Rollback**: S3 versioning keeps the previous objects; restore them (or
re-run the previous build) and invalidate again.

## 5. Check after publishing

```bash
curl -sI https://addin.example.com/manifest.xml | grep -i "HTTP/\|content-type\|cache-control"
curl -sI https://addin.example.com/taskpane.html | grep -i "HTTP/\|x-frame\|content-security"
curl -sI http://addin.example.com/taskpane.html   | grep -i "HTTP/\|location"   # expect 301 to https
```

Then open `https://addin.example.com/taskpane.html` in a browser: the login
screen appears (outside Outlook some Office.js features are unavailable; that is
expected).

## 6. Alternative: serve the files from Odoo.sh (test plan, not run)

Idea: ship `dist/` inside a module's `static/` so no AWS is needed. Questions
to answer before choosing it:

1. **Root path.** The login redirect is `https://<host>/taskpane.html`.
   Odoo serves module files under `/<module>/static/...`. Test whether a small
   controller route `/taskpane.html` (auth public) serving the file is enough,
   or whether the client must be changed to build the URL from a path setting.
   Check also `dialog.html` and `assets/*`.
2. **Build with the Odoo.sh domain**:
   `npm run build:deploy -- https://<project>.odoo.com`. Staging branches get
   other domains, so each environment needs its own build and manifest.
   Check the add-in works on a staging build before production.
3. **Headers.** With `curl -I` on the served files check: no
   `X-Frame-Options` / CSP `frame-ancestors` blocking Outlook, a correct
   `Content-Type` for the manifest, and the static caching Odoo applies
   (a stale `taskpane.js` after a deploy is the typical symptom).
4. **Same origin as Odoo.** The add-in then runs on the Odoo origin; a flaw in
   the add-in code could reach the Odoo session. Decide if that is acceptable.
   The add-in also stores its API key in `localStorage` of that origin.
5. **Login dialog.** Run the full flow in Outlook web: dialog opens, Odoo login,
   redirect to `/taskpane.html?success=1&auth_code=...`, token exchange.
6. **Update path.** Each add-in change then needs an Odoo.sh commit and build
   (a module change, with a restart). Compare with `aws s3 sync`.
7. **Built files in git.** The `dist/` output would be committed to the Odoo
   repository (large minified files, noisy diffs); decide if that is acceptable.

Pass criteria: the five checks above pass in Outlook web and desktop on a
staging build. Otherwise keep S3 + CloudFront.
