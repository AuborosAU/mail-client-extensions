#!/usr/bin/env node
/**
 * Builds the add-in once and renders one manifest per environment.
 *
 *   npm run build:deploy -- --staging-origin https://s.example.com --production-origin https://p.example.com
 *   npm run build:deploy -- ... --manifest-only
 *
 * Origins can also come from deploy/addin.config.json ("origin") or from the
 * STAGING_ORIGIN / PRODUCTION_ORIGIN environment variables.
 *
 * Output (nothing is uploaded):
 *   dist/                         static site, the same files for every environment
 *   dist/manifest.staging.xml     manifest for the staging server
 *   dist/manifest.production.xml  manifest for the production server
 *
 * The bundle reads its own URL at runtime (see src/taskpane/api.js), so the
 * same files work on both servers and the same commit can move from the
 * staging branch to production.
 */
const fs = require('fs');
const path = require('path');
const { spawnSync } = require('child_process');
const sax = require('sax');

const ROOT = path.resolve(__dirname, '..');
const CONFIG_PATH = path.join(__dirname, 'addin.config.json');
const TEMPLATE_PATH = path.join(ROOT, 'manifest.template.xml');
const DIST_DIR = path.join(ROOT, 'dist');
const PLACEHOLDER = /\{\{([A-Z_]+)\}\}/g;
// What a manifest must not claim: mobile clients are not supported
const FORBIDDEN_IN_MANIFEST = ['MobileFormFactor', 'PhoneSettings', 'TabletSettings', 'localhost'];

function fail(message) {
    console.error('ERROR: ' + message);
    process.exit(1);
}

function parseArguments(argv) {
    const options = { manifestOnly: false, origins: {} };
    const args = argv.slice(2);
    for (let i = 0; i < args.length; i++) {
        const arg = args[i];
        if (arg === '--manifest-only') options.manifestOnly = true;
        else if (arg === '--staging-origin') options.origins.staging = args[++i];
        else if (arg === '--production-origin') options.origins.production = args[++i];
        else fail(`unknown argument "${arg}"`);
    }
    return options;
}

/** Office requires HTTPS; the origin is the scheme and host only. */
function parseOrigin(name, value) {
    if (!value) {
        fail(`no origin for ${name}: use --${name}-origin, ${name.toUpperCase()}_ORIGIN or "origin" in the config`);
    }
    let url;
    try {
        url = new URL(value);
    } catch (error) {
        fail(`invalid origin for ${name}: "${value}"`);
    }
    if (url.protocol !== 'https:') fail(`the ${name} origin must use https`);
    if (url.pathname !== '/' || url.search || url.hash) {
        fail(`the ${name} origin must be scheme and host only, e.g. https://example.odoo.com (the paths are in the config)`);
    }
    if (url.hostname === 'localhost') fail('use the dev server (npm run dev-server) for localhost');
    return url.origin;
}

function parsePath(name, value) {
    if (!/^\/[A-Za-z0-9._\/-]*[A-Za-z0-9._-]$/.test(value || '')) fail(`invalid path "${name}": "${value}"`);
    return value;
}

function escapeXmlAttribute(value) {
    return String(value)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function renderManifest(values) {
    const template = fs.readFileSync(TEMPLATE_PATH, 'utf8');
    const used = new Set();
    const rendered = template.replace(PLACEHOLDER, (match, key) => {
        if (!(key in values)) fail(`placeholder ${match} has no value`);
        used.add(key);
        return escapeXmlAttribute(values[key]);
    });
    const unused = Object.keys(values).filter((key) => !used.has(key));
    if (unused.length) fail('values not used by the template: ' + unused.join(', '));
    return rendered;
}

function assertValidManifest(name, xml) {
    const leftovers = xml.match(PLACEHOLDER);
    if (leftovers) fail(`${name}: leftover placeholders: ${leftovers.join(', ')}`);
    for (const forbidden of FORBIDDEN_IN_MANIFEST) {
        if (xml.includes(forbidden)) fail(`${name}: the manifest must not contain "${forbidden}"`);
    }
    const parser = sax.parser(true);
    parser.onerror = (error) => fail(`${name}: the manifest is not valid XML: ${error.message}`);
    parser.write(xml).close();
}

function runWebpack(staticPath) {
    const bin = path.join(ROOT, 'node_modules', '.bin', process.platform === 'win32' ? 'webpack.cmd' : 'webpack');
    const result = spawnSync(
        bin,
        ['-p', '--mode', 'production', '--https', 'false', `--env.STATIC_PATH=${staticPath}`],
        { cwd: ROOT, stdio: 'inherit', shell: process.platform === 'win32' }
    );
    if (result.status !== 0) fail('webpack build failed');
}

function main() {
    const options = parseArguments(process.argv);
    const config = JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf8'));
    const entryPath = parsePath('paths.entry', config.paths.entry);
    const staticPath = parsePath('paths.static', config.paths.static);

    const manifests = {};
    for (const [name, environment] of Object.entries(config.environments)) {
        const origin = parseOrigin(
            name,
            options.origins[name] || process.env[`${name.toUpperCase()}_ORIGIN`] || environment.origin
        );
        const { origin: _unused, ...environmentValues } = environment;
        const manifest = renderManifest({
            ...config.addin,
            ...environmentValues,
            ORIGIN: origin,
            ENTRY_URL: origin + entryPath,
            STATIC_URL: origin + staticPath,
        });
        assertValidManifest(name, manifest);
        manifests[name] = { manifest, origin, id: environmentValues.ADDIN_ID };
    }
    const ids = Object.values(manifests).map((entry) => entry.id);
    if (new Set(ids).size !== ids.length) console.warn('NOTE: the environments share the same add-in Id');

    if (!options.manifestOnly) runWebpack(staticPath);
    if (!fs.existsSync(DIST_DIR)) fs.mkdirSync(DIST_DIR);
    // the dev manifest copied by webpack is not for deployment
    fs.rmSync(path.join(DIST_DIR, 'manifest.xml'), { force: true });
    console.log('');
    for (const [name, { manifest, origin, id }] of Object.entries(manifests)) {
        fs.writeFileSync(path.join(DIST_DIR, `manifest.${name}.xml`), manifest, 'utf8');
        console.log(`dist/manifest.${name}.xml  ${origin}  id=${id}  version=${config.addin.VERSION}`);
    }
}

main();
