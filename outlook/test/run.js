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

// ------------------------------------------------------ the email as MIME
// postal-mime is written for the browser
global.self = global;
global.Blob = require('buffer').Blob;
const MB = 1024 * 1024;
const LIMITS = { singleFileLimitMb: 25, totalLimitMb: 40 };
const PNG_B64 = 'iVBORw0KGgo=';

function mime(htmlBody, parts) {
    const lines = ['From: A <a@x.test>', 'Subject: s', 'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary=B', '',
        '--B', 'Content-Type: text/html; charset=utf-8', '', htmlBody];
    for (const part of parts || []) {
        lines.push('--B', `Content-Type: ${part.type}; name="${part.name}"`,
            `Content-Disposition: ${part.disposition || 'attachment'}; filename="${part.name}"`,
            'Content-Transfer-Encoding: base64');
        if (part.cid) lines.push(`Content-ID: ${part.cid}`);
        lines.push('', part.b64 || 'QUJD');
    }
    lines.push('--B--', '');
    return Buffer.from(lines.join('\r\n')).toString('base64');
}

function fakeOffice(emlA, emlB) {
    const callbacks = { eml: null };
    const makeItem = (id, tag, eml) => ({
        itemId: id, subject: 'subject ' + tag, from: { displayName: tag, emailAddress: tag + '@x.test' },
        getAsFileAsync: (cb) => { callbacks.eml = () => cb({ status: 'ok', value: eml }); },
    });
    const A = makeItem('A', 'a', emlA || mime('<p>A</p>'));
    const B = makeItem('B', 'b', emlB || mime('<p>B</p>'));
    global.Office = {
        CoercionType: { Html: 'html' }, AsyncResultStatus: { Failed: 'failed', Succeeded: 'ok' },
        context: { mailbox: { item: A } },
    };
    return { A, B, callbacks, select: (item) => { global.Office.context.mailbox.item = item; } };
}
const tick = () => new Promise((resolve) => setTimeout(resolve, 20));

test('item: normal read returns the body, subject, sender and attachments of the one item', async () => {
    const office = fakeOffice(mime('<p>A</p>', [{ type: 'application/pdf', name: 'a.pdf' }]));
    const { collectEmailForSales } = load('utils/emailContent');
    const promise = collectEmailForSales(LIMITS);
    office.callbacks.eml();
    const email = await promise;
    assert.ok(email.bodyHtml.includes('<p>A</p>'));
    assert.strictEqual(email.subject, 'subject a');
    assert.strictEqual(email.sender.email, 'a@x.test');
    assert.deepStrictEqual(email.collected.attachments.map((a) => a[0]), ['a.pdf']);
});
test('item: switching to B while the message is read yields no payload', async () => {
    const office = fakeOffice();
    const { collectEmailForSales } = load('utils/emailContent');
    const { isItemChangedError } = load('utils/emailItem');
    const promise = collectEmailForSales(LIMITS);
    office.select(office.B);
    office.callbacks.eml();
    await assert.rejects(promise, isItemChangedError);
});
test('item: switching to B while the message is parsed yields no payload', async () => {
    const office = fakeOffice();
    const { collectEmailForSales } = load('utils/emailContent');
    const { isItemChangedError } = load('utils/emailItem');
    const promise = collectEmailForSales(LIMITS);
    office.callbacks.eml();
    office.select(office.B); // the answer is in, parsing is still running
    await assert.rejects(promise, isItemChangedError);
});
test('item: the subject and sender are captured before the first await', async () => {
    const office = fakeOffice();
    const { collectEmailForSales } = load('utils/emailContent');
    const promise = collectEmailForSales(LIMITS);
    office.select(office.B);
    office.callbacks.eml();
    await promise.then((email) => assert.fail('payload built: ' + email.subject), () => {});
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

// ------------------------------------------------------------ inline images
async function collect(emlBase64) {
    const office = fakeOffice(emlBase64);
    const { collectEmailForSales } = load('utils/emailContent');
    const promise = collectEmailForSales(LIMITS);
    office.callbacks.eml();
    return promise;
}
const QUOTED = '<div id="appendonsend"></div><blockquote>earlier reply</blockquote>';

test('inline: a cid that differs from the file name is resolved to a data URL, the quoted body stays', async () => {
    const email = await collect(mime('<p>see</p><img src="cid:plan-123" width="10">' + QUOTED,
        [{ type: 'image/png', name: 'floor-plan.png', disposition: 'inline', cid: '<plan-123>', b64: PNG_B64 }]));
    assert.ok(email.bodyHtml.includes(`<img src="data:image/png;base64,${PNG_B64}" width="10">`), email.bodyHtml);
    assert.ok(!/cid:/i.test(email.bodyHtml));
    assert.ok(email.bodyHtml.includes(QUOTED), 'quoted replies are kept');
    assert.deepStrictEqual(email.collected.attachments, [], 'embedded once, not attached twice');
});
test('inline: case, angle brackets, quotes and percent-encoding of the id do not matter', async () => {
    const email = await collect(mime("<img src='CID:Plan%2D1'><img src=\"cid:PLAN-1\">",
        [{ type: 'image/png', name: 'x.png', disposition: 'inline', cid: '<plan-1>', b64: PNG_B64 }]));
    assert.strictEqual((email.bodyHtml.match(/data:image\/png;base64/g) || []).length, 2, email.bodyHtml);
});
test('inline: an inline image the body does not use, and a pdf, stay attachments; an unknown cid is left alone', async () => {
    const email = await collect(mime('<img src="cid:other">', [
        { type: 'image/png', name: 'unused.png', disposition: 'inline', cid: '<unused>', b64: PNG_B64 },
        { type: 'application/pdf', name: 'spec.pdf', cid: '<spec>' },
    ]));
    assert.ok(email.bodyHtml.includes('src="cid:other"'));
    assert.deepStrictEqual(email.collected.attachments.map((a) => a[0]).sort(), ['spec.pdf', 'unused.png']);
});
test('inline: a svg is never embedded', async () => {
    const email = await collect(mime('<img src="cid:s">', [{ type: 'image/svg+xml', name: 's.svg', disposition: 'inline', cid: '<s>' }]));
    assert.ok(email.bodyHtml.includes('cid:s'));
    assert.deepStrictEqual(email.collected.attachments.map((a) => a[0]), ['s.svg']);
});

const PLAN = [{ type: 'image/png', name: 'plan.png', disposition: 'inline', cid: '<plan>', b64: PNG_B64 }];
const dataUrl = `data:image/png;base64,${PNG_B64}`;

test('inline: a real src="cid:plan" is embedded (control)', async () => {
    const email = await collect(mime('<img src="cid:plan">', PLAN));
    assert.ok(email.bodyHtml.includes(dataUrl));
    assert.deepStrictEqual(email.collected.attachments, []);
});
test('inline: data-src="cid:plan" is not a src: the file stays attached, the HTML is unchanged', async () => {
    const html = '<img data-src="cid:plan" src="https://example.test/placeholder.png">';
    const email = await collect(mime(html, PLAN));
    assert.ok(email.bodyHtml.includes(html), email.bodyHtml);
    assert.deepStrictEqual(email.collected.attachments.map((a) => a[0]), ['plan.png']);
});
test('inline: an <img src="cid:plan"> inside a comment is not rendered: the file stays attached', async () => {
    const html = '<p>x</p><!-- <img src="cid:plan"> --><p>y</p>';
    const email = await collect(mime(html, PLAN));
    assert.ok(email.bodyHtml.includes(html), email.bodyHtml);
    assert.deepStrictEqual(email.collected.attachments.map((a) => a[0]), ['plan.png']);
});
test('inline: cid text in script, style, textarea, other attributes or text is not an image', async () => {
    for (const html of [
        '<script>var s = "<img src=\'cid:plan\'>";</script>',
        '<style>/* <img src="cid:plan"> */</style>',
        '<textarea><img src="cid:plan"></textarea>',
        '<p>write <img src=cid:plan> as text: &lt;img src="cid:plan"&gt;</p>'.replace('<img src=cid:plan>', '&lt;img src=cid:plan&gt;'),
        '<div title="<img src=\'cid:plan\'>"></div>',
        '<img alt="src=\'cid:plan\'" src="https://example.test/a.png">',
        '<img src="https://example.test/a.png" src="cid:plan">',
        '<![CDATA[ <img src="cid:plan"> ]]>',
        '<!-- a > b <img src="cid:plan"> -->',
        '<!--[if mso]><img src="cid:plan"><![endif]-->',
        '<img',
    ]) {
        const email = await collect(mime(html, PLAN));
        assert.ok(email.bodyHtml.includes(html), 'changed: ' + html + ' -> ' + email.bodyHtml);
        assert.deepStrictEqual(email.collected.attachments.map((a) => a[0]), ['plan.png'], html);
    }
});
test('inline: real images are still found next to the fake ones, with other attributes and quote styles', async () => {
    const html = '<!-- <img src="cid:plan"> --><IMG ALT="a>b" SRC = \'cid:plan\' width=5><img class=x src=cid:plan>';
    const email = await collect(mime(html, PLAN));
    assert.ok(email.bodyHtml.includes(`<!-- <img src="cid:plan"> --><IMG ALT="a>b" SRC = '${dataUrl}' width=5><img class=x src="${dataUrl}">`), email.bodyHtml);
    assert.deepStrictEqual(email.collected.attachments, []);
});

const withId = (id) => [{ type: 'image/png', name: 'plan.png', disposition: 'inline', cid: id, b64: PNG_B64 }];

test('inline: character references in the src are decoded before the cid is matched', async () => {
    for (const [src, id] of [
        ['cid:plan&#45;1', '<plan-1>'], // numeric
        ['cid:&#x70;lan', '<plan>'], // hexadecimal
        ['cid:pl&#97n', '<plan>'], // no final ";"
        ['&#99;&#105;&#100;:plan', '<plan>'], // the scheme itself
        ['&#x63;id:plan', '<plan>'],
        ['cid&colon;plan', '<plan>'], // named
        ['cid:plan&hyphen;1', '<plan‐1>'],
        ['cid:a&amp;b', '<a&b>'],
        ['cid:a&amp;amp;b', '<a&amp;b>'],
        ['cid:plan&lowbar;1', '<plan_1>'],
        ['cid:a&AMP;b', '<a&b>'], // case matters: AMP is a reference too
        ['cid:a&VerticalLine;b', '<a|b>'],
        ['cid:a&vert;b', '<a|b>'],
        ['cid:a&midast;b', '<a*b>'],
        ['cid:a&Colon;b', '<a\u2237b>'],
        ['cid:a&LT;b&GT;c&QUOT;d', '<a<b>c"d>'],
        ['cid:caf&eacute;', '<caf\u00e9>'],
        ['cid:a&NewLine;b', '<ab>'], // removed by the URL parser, as a real newline
        ['  cid:plan  ', '<plan>'], // spaces at the ends
        ['ci\nd:pl\tan', '<plan>'], // tabs and line breaks are ignored by the URL parser
        ['CID:Plan%2D1', '<plan-1>'], // percent-encoding still works
    ]) {
        const email = await collect(mime(`<img src="${src}">`, withId(id)));
        assert.ok(email.bodyHtml.includes(dataUrl), `not embedded: ${src} -> ${email.bodyHtml}`);
        assert.deepStrictEqual(email.collected.attachments, [], src);
    }
});
test('inline: a reference that does not decode to cid:<id> leaves the file attached', async () => {
    for (const [src, id] of [
        ['cid:plan&bogus;', '<plan>'], // unknown name stays text
        ['cid:plan&#0;', '<plan>'], // NUL becomes U+FFFD
        ['cid:plan&ampx', '<plan>'], // legacy name followed by a letter is not a reference
        ['&#104;ttp://x.test/plan', '<plan>'],
        ['cid&#58;plan2', '<plan>'], // decodes to a different id
    ]) {
        const html = `<img src="${src}">`;
        const email = await collect(mime(html, withId(id)));
        assert.ok(email.bodyHtml.includes(html), `changed: ${src} -> ${email.bodyHtml}`);
        assert.deepStrictEqual(email.collected.attachments.map((a) => a[0]), ['plan.png'], src);
    }
});
test('inline: decodeHtmlAttribute edge cases', () => {
    const { decodeHtmlAttribute } = load('utils/attachments');
    assert.strictEqual(decodeHtmlAttribute('&#x1F600;'), '\u{1F600}');
    assert.strictEqual(decodeHtmlAttribute('&#xD800;&#1114112;'), '��');
    assert.strictEqual(decodeHtmlAttribute('a&amp'), 'a&');
    assert.strictEqual(decodeHtmlAttribute('a&amp=b'), 'a&amp=b');
    assert.strictEqual(decodeHtmlAttribute('&lt;&gt;&quot;&apos;'), '<>"\'');
    assert.strictEqual(decodeHtmlAttribute('plain'), 'plain');
    assert.strictEqual(decodeHtmlAttribute('a&nbsp;b'), 'a\u00a0b'); // not in a Content-ID: header text trims it
    assert.strictEqual(decodeHtmlAttribute('&AMP;&VerticalLine;&amp;'), '&|&');
    assert.strictEqual(decodeHtmlAttribute('&amp=x&ampx&amp;'), '&amp=x&ampx&');
    assert.strictEqual(decodeHtmlAttribute('&'), '&');
});

// -------------------------------------------------------------- size limits
const part = (name, megabytes) => ({ filename: name, mimeType: 'application/pdf', disposition: 'attachment', content: new ArrayBuffer(megabytes * MB) });
const prepare = (parts) => load('utils/attachments').prepareEmailContent({ html: '<p>x</p>', attachments: parts }, LIMITS);

test('size: a 20 MB plan and a 10 MB specification are both sent (total 30 MB, under 40)', () => {
    const { collected } = prepare([part('plan.pdf', 20), part('spec.pdf', 10)]);
    assert.deepStrictEqual(collected.attachments.map((a) => a[0]), ['plan.pdf', 'spec.pdf']);
    assert.deepStrictEqual(collected.issues, []);
    assert.strictEqual(collected.sizeExceeded, null);
});
test('size: one file above 25 MB is skipped and named, the others are sent', () => {
    const { collected } = prepare([part('huge.pdf', 26), part('small.pdf', 1)]);
    assert.deepStrictEqual(collected.attachments.map((a) => a[0]), ['small.pdf']);
    assert.deepStrictEqual(collected.issues.map((i) => [i.name, i.reason]), [['huge.pdf', 'too_big']]);
    assert.strictEqual(collected.sizeExceeded, null);
});
test('size: exactly 25 MB in one file and exactly 40 MB in total are accepted', () => {
    assert.strictEqual(prepare([part('a.pdf', 25)]).collected.attachments.length, 1);
    assert.strictEqual(prepare([part('a.pdf', 20), part('b.pdf', 20)]).collected.attachments.length, 2);
});
test('size: a total above 40 MB sends no file and says so', () => {
    const { collected } = prepare([part('a.pdf', 15), part('b.pdf', 15), part('c.pdf', 15)]);
    assert.deepStrictEqual(collected.attachments, []);
    assert.ok(collected.sizeExceeded && collected.sizeExceeded.totalBytes === 45 * MB);
    assert.deepStrictEqual(collected.sizeExceeded.names, ['a.pdf', 'b.pdf', 'c.pdf']);
});
test('size: a skipped oversized file does not count in the total', () => {
    const { collected } = prepare([part('huge.pdf', 30), part('a.pdf', 20), part('b.pdf', 20)]);
    assert.deepStrictEqual(collected.attachments.map((a) => a[0]), ['a.pdf', 'b.pdf']);
    assert.strictEqual(collected.issues.length, 1);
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
