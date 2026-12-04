#!/usr/bin/env node
/**
 * Builds the add-in for a hosting base URL and renders the manifest.
 *
 *   npm run build:deploy -- https://addin.example.com
 *   BASE_URL=https://addin.example.com npm run build:deploy
 *   npm run build:deploy -- https://addin.example.com --manifest-only
 *
 * Output: dist/ (static site) with dist/manifest.xml ready to deploy.
 * Values of the manifest come from deploy/addin.config.json (single source);
 * the template is manifest.template.xml. Nothing is uploaded.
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

function fail(message) {
    console.error('ERROR: ' + message);
    process.exit(1);
}

function parseArguments(argv) {
    const args = argv.slice(2);
    const manifestOnly = args.includes('--manifest-only');
    const baseUrl = args.find((arg) => !arg.startsWith('--')) || process.env.BASE_URL;
    return { manifestOnly, baseUrl };
}

/** Office requires HTTPS; the client builds URLs as 'https://' + host, so only an origin is valid. */
function parseBaseUrl(value) {
    if (!value) fail('missing base URL. Usage: npm run build:deploy -- https://addin.example.com');
    let url;
    try {
        url = new URL(value);
    } catch (error) {
        fail(`invalid base URL "${value}"`);
    }
    if (url.protocol !== 'https:') fail('the base URL must use https');
    if (url.pathname !== '/' || url.search || url.hash) {
        fail('the base URL must be a bare origin (no path, query or fragment), e.g. https://addin.example.com');
    }
    if (url.hostname === 'localhost') fail('use the dev server (npm run dev-server) for localhost');
    return { origin: url.origin, host: url.host };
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

function assertValidManifest(xml) {
    const leftovers = xml.match(PLACEHOLDER);
    if (leftovers) fail('leftover placeholders: ' + leftovers.join(', '));
    if (/localhost/.test(xml)) fail('the manifest still references localhost');
    const parser = sax.parser(true);
    parser.onerror = (error) => fail('the manifest is not valid XML: ' + error.message);
    parser.write(xml).close();
}

function runWebpack(host) {
    const bin = path.join(ROOT, 'node_modules', '.bin', process.platform === 'win32' ? 'webpack.cmd' : 'webpack');
    const result = spawnSync(
        bin,
        ['-p', '--mode', 'production', '--https', 'false', `--env.DOMAIN=${host}`],
        { cwd: ROOT, stdio: 'inherit', shell: process.platform === 'win32' }
    );
    if (result.status !== 0) fail('webpack build failed');
}

function main() {
    const { manifestOnly, baseUrl } = parseArguments(process.argv);
    const { origin, host } = parseBaseUrl(baseUrl);
    const config = JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf8'));
    const manifest = renderManifest({ ...config, BASE_URL: origin });
    assertValidManifest(manifest);
    if (!manifestOnly) runWebpack(host);
    if (!fs.existsSync(DIST_DIR)) fs.mkdirSync(DIST_DIR);
    // overwrite the dev manifest copied by webpack
    fs.writeFileSync(path.join(DIST_DIR, 'manifest.xml'), manifest, 'utf8');
    console.log(`\nBuilt for ${origin}\n  dist/manifest.xml  id=${config.ADDIN_ID} version=${config.VERSION}`);
}

main();
