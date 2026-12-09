#!/usr/bin/env node
/**
 * Copies the build (dist/) into the static folder of the Odoo module that serves
 * it: <sale_mail_plugin>/static/addin. Source maps and manifests are left out.
 * It only writes in that folder; it does not run git.
 *
 *   npm run copy:module -- <path to the sale_mail_plugin folder> [--keep 1]
 *   SALE_MAIL_PLUGIN_DIR=<path> npm run copy:module
 *
 * Files of the last releases are kept: the file names carry a hash, so a page
 * still cached by a client keeps loading the scripts of its own release. Older
 * files are deleted. The releases are listed in releases.json (same folder).
 */
const fs = require('fs');
const path = require('path');

const DIST_DIR = path.resolve(__dirname, '..', 'dist');
const RELEASES_FILE = 'releases.json';
const EXCLUDED = (name) => name.endsWith('.map') || /^manifest(\..+)?\.xml$/.test(name);

function fail(message) {
    console.error('ERROR: ' + message);
    process.exit(1);
}

function listFiles(root, current = root) {
    return fs.readdirSync(current, { withFileTypes: true }).flatMap((entry) => {
        const full = path.join(current, entry.name);
        if (entry.isDirectory()) return listFiles(root, full);
        return EXCLUDED(entry.name) ? [] : [path.relative(root, full).split(path.sep).join('/')];
    });
}

function parseArguments(argv) {
    const args = argv.slice(2);
    let moduleDir = process.env.SALE_MAIL_PLUGIN_DIR;
    let keep = 1;
    for (let i = 0; i < args.length; i++) {
        if (args[i] === '--keep') keep = Number(args[++i]);
        else if (!args[i].startsWith('--')) moduleDir = args[i];
        else fail(`unknown argument "${args[i]}"`);
    }
    if (!moduleDir) fail('give the sale_mail_plugin folder as argument or in SALE_MAIL_PLUGIN_DIR');
    if (!Number.isInteger(keep) || keep < 0) fail('--keep must be a number >= 0');
    return { moduleDir: path.resolve(moduleDir), keep };
}

function main() {
    const { moduleDir, keep } = parseArguments(process.argv);
    if (!fs.existsSync(path.join(moduleDir, '__manifest__.py'))) fail(`${moduleDir} is not an Odoo module`);
    if (!fs.existsSync(path.join(DIST_DIR, 'taskpane.html'))) fail('dist/ is empty: run npm run build:deploy first');
    const target = path.join(moduleDir, 'static', 'addin');
    fs.mkdirSync(target, { recursive: true });

    const files = listFiles(DIST_DIR);
    const releasesPath = path.join(target, RELEASES_FILE);
    const releases = fs.existsSync(releasesPath) ? JSON.parse(fs.readFileSync(releasesPath, 'utf8')) : [];
    // the same files again (nothing changed) is not a new release
    const sameAsLast = releases.length && JSON.stringify(releases[releases.length - 1]) === JSON.stringify(files);
    const history = sameAsLast ? releases : releases.concat([files]);
    const kept = history.slice(-(keep + 1));

    for (const file of files) {
        const destination = path.join(target, file);
        fs.mkdirSync(path.dirname(destination), { recursive: true });
        fs.copyFileSync(path.join(DIST_DIR, file), destination);
    }
    const wanted = new Set(kept.flat().concat(RELEASES_FILE));
    const removed = listFiles(target).filter((file) => !wanted.has(file));
    for (const file of removed) fs.rmSync(path.join(target, file));
    fs.writeFileSync(releasesPath, JSON.stringify(kept, null, 2) + '\n', 'utf8');

    const total = listFiles(target).reduce((sum, file) => sum + fs.statSync(path.join(target, file)).size, 0);
    console.log(`Copied ${files.length} files to ${target}`);
    console.log(`Removed ${removed.length} old files; the folder now holds ${(total / 1048576).toFixed(2)} MB`);
}

main();
