// Unit tests of the logic that must not regress (no test framework in this fork:
// TypeScript is transpiled on the fly, Node's assert does the checking).
// Run: npm run test:unit
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const ts = require('typescript');

const SRC = path.join(__dirname, '..', 'src');
const cache = {};
function load(rel) {
    const file = path.join(SRC, rel);
    if (cache[file]) return cache[file].exports;
    const out = ts.transpileModule(fs.readFileSync(file + '.ts', 'utf8'), {
        compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2017 },
    }).outputText;
    const module = { exports: {} };
    cache[file] = module;
    vm.runInThisContext(
        '(function (exports, require, module) {' + out + '\n})',
    )(module.exports, (name) => (name.startsWith('.') ? load(path.join(path.dirname(rel), name)) : require(name)), module);
    return module.exports;
}

const tests = [];
const test = (name, fn) => tests.push([name, fn]);

// ---------------------------------------------------------------- dialog.html
function loadDialogRedirect() {
    const html = fs.readFileSync(path.join(SRC, 'taskpane/components/Login/dialog.html'), 'utf8');
    const script = html.match(/<script>([\s\S]*)<\/script>/)[1];
    const ctx = { URL, URLSearchParams, window: { location: { search: '' }, localStorage: { getItem: () => null } },
        document: { getElementById: () => ({}) } };
    vm.createContext(ctx);
    vm.runInContext(script, ctx);
    return (search, stored) => vm.runInContext('resolveLoginRedirect', ctx)(search, stored);
}
const q = (value) => '?dialogredir=' + encodeURIComponent(value);

test('dialog: the normal login address is accepted, query intact', () => {
    const resolve = loadDialogRedirect();
    const login = 'https://erp.example.com/web/login?redirect=' + encodeURIComponent('/mail_plugin/auth?scope=a&redirect=b');
    assert.strictEqual(resolve(q(login), 'https://erp.example.com'), login);
    assert.strictEqual(resolve(q(login), null), login);
});
test('dialog: javascript:, data:, vbscript: and blob: are refused', () => {
    const resolve = loadDialogRedirect();
    for (const bad of ['javascript:alert(1)', 'JaVaScRiPt:alert(1)', ' javascript:alert(1)', 'data:text/html,<script>1</script>',
        'vbscript:x', 'blob:https://erp.example.com/x', 'http://erp.example.com/web/login', '//evil.test/web/login',
        '/web/login', 'https://user:pw@erp.example.com/web/login', 'not a url', '']) {
        assert.strictEqual(resolve(q(bad), 'https://erp.example.com'), null, bad);
        assert.strictEqual(resolve(q(bad), null), null, bad);
    }
    assert.strictEqual(resolve('', null), null);
    assert.strictEqual(resolve('?dialogredir=javascript:alert(1)', null), null);
});
test('dialog: another host or another path than the login page is refused', () => {
    const resolve = loadDialogRedirect();
    assert.strictEqual(resolve(q('https://evil.test/web/login'), 'https://erp.example.com'), null);
    assert.strictEqual(resolve(q('https://erp.example.com/web/session/logout'), 'https://erp.example.com'), null);
    assert.strictEqual(resolve(q('https://erp.example.com/web/login/../x'), 'https://erp.example.com'), null);
});

// ------------------------------------------------- email item changed mid-read
function fakeOffice() {
    const callbacks = { body: null, attachments: {} };
    const makeItem = (id, tag) => ({
        itemId: id, subject: 'subject ' + tag, from: { displayName: tag, emailAddress: tag + '@x.test' },
        attachments: [{ id: 'att-' + tag, name: tag + '.pdf', size: 10, attachmentType: 'file', isInline: false }],
        body: { getAsync: (_type, cb) => { callbacks.body = cb; } },
        getAttachmentContentAsync: (aid, cb) => { callbacks.attachments[aid] = cb; },
    });
    const A = makeItem('A', 'a');
    const B = makeItem('B', 'b');
    global.Office = {
        CoercionType: { Html: 'html' }, AsyncResultStatus: { Failed: 'failed', Succeeded: 'ok' },
        context: { mailbox: { item: A } },
    };
    return { A, B, callbacks, select: (item) => { global.Office.context.mailbox.item = item; } };
}
const tick = () => new Promise((resolve) => setImmediate(resolve));
const bodyOk = (value) => ({ status: 'ok', value });
const attOk = () => ({ status: 'ok', value: { content: 'QUJD', format: 'base64' } });

test('item: normal read returns the body and attachments of the one item', async () => {
    const office = fakeOffice();
    const { collectEmailForSales } = load('utils/emailContent');
    const promise = collectEmailForSales(20);
    office.callbacks.body(bodyOk('<p>A</p>'));
    await tick();
    office.callbacks.attachments['att-a'](attOk());
    const email = await promise;
    assert.strictEqual(email.bodyHtml, '<p>A</p>');
    assert.strictEqual(email.subject, 'subject a');
    assert.strictEqual(email.sender.email, 'a@x.test');
    assert.deepStrictEqual(email.collected.attachments.map((a) => a[0]), ['a.pdf']);
});
test('item: switching to B while the body is read yields no payload', async () => {
    const office = fakeOffice();
    const { collectEmailForSales } = load('utils/emailContent');
    const { isItemChangedError } = load('utils/emailItem');
    const promise = collectEmailForSales(20);
    office.select(office.B);
    office.callbacks.body(bodyOk('<p>A</p>'));
    await assert.rejects(promise, isItemChangedError);
    assert.strictEqual(office.callbacks.attachments['att-b'], undefined, 'no attachment of B was ever read');
    assert.strictEqual(office.callbacks.attachments['att-a'], undefined, 'no attachment was read after the change');
});
test('item: switching to B while an attachment is read yields no payload', async () => {
    const office = fakeOffice();
    const { collectEmailForSales } = load('utils/emailContent');
    const { isItemChangedError } = load('utils/emailItem');
    const promise = collectEmailForSales(20);
    office.callbacks.body(bodyOk('<p>A</p>'));
    await tick();
    office.select(office.B);
    office.callbacks.attachments['att-a'](attOk());
    await assert.rejects(promise, isItemChangedError);
});
test('item: subject, sender and attachments always come from the captured item', async () => {
    const office = fakeOffice();
    const { collectEmailForSales } = load('utils/emailContent');
    const promise = collectEmailForSales(20);
    office.select(office.B); // changes before the body answer; nothing of B may leak
    office.callbacks.body(bodyOk('<p>A</p>'));
    await promise.then(
        (email) => assert.fail('payload built: ' + email.subject + ' / ' + email.sender.email),
        () => {},
    );
});
test('item: isStillSelected is false after the selection moves, true before', () => {
    const office = fakeOffice();
    const { isStillSelected } = load('utils/emailContent');
    const reference = { item: office.A, itemId: 'A' };
    assert.strictEqual(isStillSelected(reference), true);
    office.select(office.B);
    assert.strictEqual(isStillSelected(reference), false);
    office.select(null);
    assert.strictEqual(isStillSelected(reference), false);
});

(async () => {
    let failed = 0;
    for (const [name, fn] of tests) {
        try {
            await fn();
            console.log('ok   ' + name);
        } catch (error) {
            failed++;
            console.log('FAIL ' + name + '\n     ' + (error && error.stack || error));
        }
    }
    console.log(`\n${tests.length - failed}/${tests.length} passed`);
    process.exit(failed ? 1 : 0);
})();
