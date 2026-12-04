const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const http = require('node:http');
const path = require('node:path');

let chromium;
try {
    ({ chromium } = require('playwright'));
} catch {
    chromium = null;
}

const helperPath = path.join(__dirname, '../static/js/mail-privacy.js');
const extensionHelperPath = path.join(__dirname, '../browser-extension/mail-privacy.js');
const mainEmailSource = fs.readFileSync(path.join(__dirname, '../static/js/index/05-emails.js'), 'utf8');
const inlineImagePrivacySource = mainEmailSource.slice(
    mainEmailSource.indexOf('function buildAttachmentDownloadUrl(email, attachment) {'),
    mainEmailSource.indexOf('function resolveCidAttachment(email, cidValue, imgEl) {')
);
const fullscreenSource = mainEmailSource.slice(
    mainEmailSource.indexOf('function openFullscreenEmail() {'),
    mainEmailSource.indexOf('// 切换信任模式')
);
const mainDetailSource = mainEmailSource.slice(
    mainEmailSource.indexOf('function renderEmailDetail(email) {'),
    mainEmailSource.indexOf('// 动态调整 iframe 高度')
);
const shareSource = fs.readFileSync(path.join(__dirname, '../static/js/email-share.js'), 'utf8');
const sharedRenderSource = shareSource.slice(
    shareSource.indexOf('function normalizeContentId(value) {'),
    shareSource.indexOf('function renderAttachments(attachments) {')
);
const composeSource = fs.readFileSync(path.join(__dirname, '../static/js/index/13-compose.js'), 'utf8');
const historyPreviewSource = composeSource.slice(
    composeSource.indexOf('function sanitizeComposeHistoryPreviewHtml('),
    composeSource.indexOf('function setComposeAiSidebarVisible(visible) {')
);
const extensionSource = fs.readFileSync(path.join(__dirname, '../browser-extension/sidepanel.js'), 'utf8');
const extensionBodyRendererSource = extensionSource.slice(
    extensionSource.indexOf('function normalizeMailContentId(value) {'),
    extensionSource.indexOf('async function loadRawEmail(config, targetId, context) {')
);
const browserAvailable = chromium && fs.existsSync(chromium.executablePath());
const pixel = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jG0sAAAAASUVORK5CYII=',
    'base64'
);

function listen(server) {
    return new Promise(resolve => server.listen(0, '127.0.0.1', () => resolve(server.address().port)));
}

function close(server) {
    return new Promise(resolve => server.close(resolve));
}

async function assertLoadedImage(locator, message) {
    const loaded = await locator.evaluate(image => {
        if (image.complete) return image.naturalWidth === 1;
        return new Promise(resolve => {
            image.addEventListener('load', () => resolve(image.naturalWidth === 1), { once: true });
            image.addEventListener('error', () => resolve(false), { once: true });
        });
    });
    assert.equal(loaded, true, message);
}

function createServer(handler) {
    return http.createServer((request, response) => {
        response.setHeader('Access-Control-Allow-Origin', '*');
        response.setHeader('Cache-Control', 'no-store');
        handler(request, response);
    });
}

test('extension ships the same privacy helper before its reader script', () => {
    assert.deepEqual(fs.readFileSync(extensionHelperPath), fs.readFileSync(helperPath), 'the extension helper should be byte-for-byte identical to the web helper');
    const extensionHtml = fs.readFileSync(path.join(__dirname, '../browser-extension/sidepanel.html'), 'utf8');
    assert.match(extensionHtml, /<script\s+src=["']mail-privacy\.js["']><\/script>\s*<script\s+src=["']sidepanel\.js["']/i);
});

test('email readers block remote tracking images until one-time consent', {
    skip: browserAvailable ? false : 'Playwright Chromium is unavailable in this environment',
    timeout: 30000
}, async t => {
    assert.ok(fs.existsSync(helperPath), 'mail privacy helper should be present');
    const remoteRequests = [];
    const remoteReferers = [];
    const inlineRequests = [];
    const remoteServer = createServer((request, response) => {
        remoteRequests.push(request.url);
        remoteReferers.push(request.headers.referer || null);
        response.writeHead(200, { 'Content-Type': 'image/png' });
        response.end(pixel);
    });
    const remotePort = await listen(remoteServer);
    const remoteOrigin = `http://127.0.0.1:${remotePort}`;

    const appServer = createServer((request, response) => {
        if (request.url === '/mail-privacy.js') {
            response.writeHead(200, { 'Content-Type': 'text/javascript; charset=utf-8' });
            response.end(fs.readFileSync(helperPath));
            return;
        }
        if (request.url === '/request-count') {
            response.writeHead(200, { 'Content-Type': 'application/json' });
            response.end(JSON.stringify({ count: remoteRequests.length }));
            return;
        }
        if (request.url.startsWith('/inline/')) {
            inlineRequests.push(request.url);
            response.writeHead(200, { 'Content-Type': 'image/png' });
            response.end(pixel);
            return;
        }
        response.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        response.end('<!doctype html><meta charset="utf-8"><title>Local mail privacy test</title><main id="readers"></main>');
    });
    const appPort = await listen(appServer);
    const appOrigin = `http://127.0.0.1:${appPort}`;
    let browser;

    t.after(async () => {
        if (browser) await browser.close();
        await close(appServer);
        await close(remoteServer);
    });

    browser = await chromium.launch({ headless: true });
    const page = await browser.newPage();
    await page.goto(appOrigin);
    await page.addScriptTag({ url: `${appOrigin}/mail-privacy.js` });

    const html = `
        <img alt="tracking pixel" src="${remoteOrigin}/tracker/pixel?recipient=first">
        <img alt="srcset tracker" src="data:image/gif;base64,R0lGODlhAQABAAD/ACwAAAAAAQABAAACADs="
             srcset="${remoteOrigin}/tracker/srcset?recipient=first 1x">
        <picture><source srcset="${remoteOrigin}/tracker/source?recipient=first 2x">
            <img alt="picture tracker" src="data:image/gif;base64,R0lGODlhAQABAAD/ACwAAAAAAQABAAACADs=" width="1" height="1">
        </picture>
        <div id="background" style="width:8px;height:8px;background-image:url('${remoteOrigin}/tracker/background?recipient=first')"></div>
        <style>#stylesheet-background{width:8px;height:8px;background-image:url('${remoteOrigin}/tracker/stylesheet?recipient=first')}</style>
        <div id="stylesheet-background"></div>
        <table><tbody><tr><td id="table-background" background="${remoteOrigin}/tracker/table-background?recipient=first"></td></tr></tbody></table>
        <body background="${remoteOrigin}/tracker/body-background?recipient=first">
        <img id="inline-attachment" alt="inline attachment" src="${appOrigin}/inline/image?id=message-1">
        <img id="embedded-data" alt="embedded image" src="data:image/gif;base64,R0lGODlhAQABAAD/ACwAAAAAAQABAAACADs=" width="1" height="1">
        <a id="campaign-link" href="${remoteOrigin}/story?utm_source=newsletter&utm_campaign=spring&item=123">Story</a>
        <a id="product-link" href="${remoteOrigin}/products/widget?id=a%2Bb%20c&utm_source=newsletter#reviews">Product</a>
        <a id="signed-link" href="${remoteOrigin}/order/status?utm_source=newsletter&order_id=123&token=signed-456">Order status</a>
        <a id="unsubscribe-link" href="${remoteOrigin}/unsubscribe?utm_medium=email&email=user%40example.test&List-Unsubscribe=unsubscribe&signature=signed-789">Unsubscribe</a>
        </body>
    `;

    await page.evaluate(async ({ html, appOrigin }) => {
        const frame = document.createElement('iframe');
        frame.id = 'first-reader';
        frame.setAttribute('sandbox', 'allow-same-origin');
        document.querySelector('#readers').appendChild(frame);
        await MailPrivacy.mount(frame, html, {
            inlineImageUrls: [`${appOrigin}/inline/image?id=message-1`],
            style: 'body{margin:0} img{max-width:100%}',
            sanitize: content => content
        });
    }, { html, appOrigin });

    await page.waitForFunction(() => {
        const image = document.querySelector('#first-reader')?.contentDocument?.querySelector('#inline-attachment');
        return image?.complete && image.naturalWidth === 1;
    });
    await page.waitForTimeout(250);

    assert.deepEqual(remoteRequests, [], 'opening the message must not request remote tracking images');
    assert.deepEqual(inlineRequests, ['/inline/image?id=message-1'], 'an explicitly allowed inline attachment should load');
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#embedded-data').naturalWidth), 1);
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#background').style.backgroundImage.includes('127.0.0.1')), false);
    assert.equal(await page.locator('#first-reader').evaluate(frame => getComputedStyle(frame.contentDocument.querySelector('#stylesheet-background')).backgroundImage.includes('127.0.0.1')), false);
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#table-background').getAttribute('background')?.includes('127.0.0.1') || false), false);
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.body.getAttribute('background')), null, 'legacy body backgrounds should be blocked before consent');
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('picture source').getAttribute('srcset')?.includes('127.0.0.1') || false), false);
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#campaign-link').href.includes('utm_')), false);
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#campaign-link').search), '?item=123');
    assert.equal(
        await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#product-link').getAttribute('href')),
        `${remoteOrigin}/products/widget?id=a%2Bb%20c#reviews`,
        'cleaning tracking parameters should preserve unrelated encoded query bytes and the fragment exactly'
    );
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#signed-link').search), '?utm_source=newsletter&order_id=123&token=signed-456');
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#unsubscribe-link').pathname), '/unsubscribe');
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.querySelector('#unsubscribe-link').search), '?utm_medium=email&email=user%40example.test&List-Unsubscribe=unsubscribe&signature=signed-789');

    const notice = page.locator('#first-reader').locator('xpath=preceding-sibling::*[1]');
    const consent = notice.locator('button', { hasText: '仅本次加载' });
    await consent.waitFor({ state: 'visible' });
    await consent.click();
    await page.waitForFunction(() => document.querySelector('#first-reader')?.contentDocument?.querySelector('img[src*="/tracker/pixel"]')?.naturalWidth === 1);
    await page.waitForFunction(async () => (await (await fetch('/request-count')).json()).count === 7);
    assert.equal(remoteRequests.length, 7, 'the explicit click should load this message’s remote sources once, including the legacy body background');
    assert.ok(remoteRequests.includes('/tracker/body-background?recipient=first'));
    assert.equal(await page.locator('#first-reader').evaluate(frame => frame.contentDocument.body.getAttribute('background')), `${remoteOrigin}/tracker/body-background?recipient=first`);
    assert.equal(remoteReferers.length, remoteRequests.length);
    assert.ok(remoteReferers.every(referer => referer === null), 'allowed image requests, including CSS backgrounds, must omit Referer');

    const secondHtml = html.replaceAll('recipient=first', 'recipient=second').replace('inline/image?id=message-1', 'inline/image?id=message-2');
    await page.evaluate(async ({ html, appOrigin }) => {
        const frame = document.createElement('iframe');
        frame.id = 'second-reader';
        frame.setAttribute('sandbox', 'allow-same-origin');
        document.querySelector('#readers').appendChild(frame);
        await MailPrivacy.mount(frame, html, {
            inlineImageUrls: [`${appOrigin}/inline/image?id=message-2`],
            style: 'body{margin:0} img{max-width:100%}',
            sanitize: content => content
        });
    }, { html: secondHtml, appOrigin });
    await page.waitForFunction(() => {
        const image = document.querySelector('#second-reader')?.contentDocument?.querySelector('#inline-attachment');
        return image?.complete && image.naturalWidth === 1;
    });
    await page.waitForTimeout(250);
    assert.equal(remoteRequests.length, 7, 'consent for one message must not load images in a second message');
    assert.ok(inlineRequests.includes('/inline/image?id=message-1'));
    assert.ok(inlineRequests.includes('/inline/image?id=message-2'));
    assert.equal(await page.locator('#second-reader').locator('xpath=preceding-sibling::*[1]').locator('button', { hasText: '仅本次加载' }).isVisible(), true);
});

test('main detail, trust mode, fullscreen, and public share use the privacy reader', {
    skip: browserAvailable ? false : 'Playwright Chromium is unavailable in this environment',
    timeout: 30000
}, async t => {
    const remoteRequests = [];
    const remoteReferers = [];
    const inlineRequests = [];
    const remoteServer = createServer((request, response) => {
        remoteRequests.push(request.url);
        remoteReferers.push(request.headers.referer || null);
        response.writeHead(200, { 'Content-Type': 'image/png' });
        response.end(pixel);
    });
    const remotePort = await listen(remoteServer);
    const remoteOrigin = 'http://127.0.0.1:' + remotePort;
    const appServer = createServer((request, response) => {
        if (request.url === '/request-count') {
            response.writeHead(200, { 'Content-Type': 'application/json' });
            response.end(JSON.stringify({ count: remoteRequests.length }));
            return;
        }
        if (request.url.startsWith('/inline/') || request.url.startsWith('/api/email/') || request.url.startsWith('/api/share/')) {
            inlineRequests.push(request.url);
            response.writeHead(200, { 'Content-Type': 'image/png' });
            response.end(pixel);
            return;
        }
        response.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        response.end('<!doctype html><meta charset="utf-8"><main id="readers"></main><div id="emailDetail"></div><div id="fullscreenEmailModal"><div id="fullscreenEmailTitle"></div><div id="fullscreenEmailContent"></div></div><div id="shareBody"></div><div id="composeHistoryPreview" hidden><div id="composeHistoryPreviewTitle"></div><div id="composeHistoryPreviewBody"></div></div>');
    });
    const appPort = await listen(appServer);
    const appOrigin = 'http://127.0.0.1:' + appPort;
    let browser;

    t.after(async () => {
        if (browser) await browser.close();
        await close(appServer);
        await close(remoteServer);
    });

    browser = await chromium.launch({ headless: true });
    const page = await browser.newPage();
    await page.goto(appOrigin);
    await page.addScriptTag({ path: helperPath });

    const mainHarness = [
        'let isTrustedMode = false;',
        "let emailTranslateViewMode = 'original';",
        "let emailTranslateActiveProvider = '';",
        "let emailTranslateInFlightProvider = '';",
        'const normalDetailIframeResizeResources = { timers: [], observer: null };',
        'function cleanupNormalDetailIframeResizeResources() {}',
        'function cleanupFullscreenIframeResizeResources() {}',
        'function updateModalBodyState() {}',
        'function adjustFullscreenIframeHeight() {}',
        'function isMobileLayout() { return false; }',
        "function escapeHtml(value) { return String(value || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\"/g, '&quot;'); }",
        "function formatDate() { return ''; }",
        "function renderEmailDetailNoteRow() { return ''; }",
        "function renderAttachmentSection() { return ''; }",
        'function updateTranslateEmailButtonLabel() {}',
        'function rewriteEmailHtmlInlineImages(html) { return html; }',
        'let currentAccount = "";',
        'let currentFolder = "inbox";',
        'function getEmailAccountAddress(email) { return email.account_email || ""; }',
        'function getCurrentEmailRemoteActionMethod() { return "graph"; }',
        'function isAggregatedInboxMode() { return false; }',
        'function appendEmailIdModeParam() {}',
        inlineImagePrivacySource,
        'const DOMPurify = { sanitize: html => html };',
        'window.setReaderTrustMode = value => { isTrustedMode = value; };',
        mainDetailSource,
        fullscreenSource
    ].join('\n');
    await page.addScriptTag({ content: mainHarness });

    const historyFixture = {
        id: 'history-message', subject: 'History', from: 'history@example.test', to: 'reader@example.test',
        date: '', account_email: 'reader@example.test', folder: 'inbox', id_mode: 'graph', body_type: 'html',
        attachments: [{ id: 'history-inline', content_id: 'logo@history', content_type: 'image/png' }],
        body: '<img alt="history tracker" src="' + remoteOrigin + '/tracker/history"><img alt="history inline" src="cid:logo@history">'
    };
    const historyHarness = [
        'let composeHistoryState = { emails: [{ id: "history-message", subject: "History", from: "history@example.test", to: "reader@example.test" }] };',
        'let composeHistoryPreviewEmail = null;',
        "let composeHistoryTranslateView = 'original';",
        'let composeHistoryTranslateBusy = false;',
        'function getContactHistoryLoadContext() { return { accountEmail: "reader@example.test", folder: "inbox" }; }',
        'function updateComposeHistoryTranslateButton() {}',
        'function fetchWithTimeout() { return Promise.resolve({ ok: true, json: async () => ({ success: true, email: window.historyFixture }) }); }',
        historyPreviewSource,
        'window.historyFixture = ' + JSON.stringify(historyFixture) + ';',
        'window.openFixtureHistoryPreview = index => openComposeHistoryPreview(index);'
    ].join('\n');
    await page.addScriptTag({ content: historyHarness });

    const mainEmail = {
        id: 'main-message', subject: 'Test', from: 'sender@example.test', to: 'reader@example.test',
        date: '', body_type: 'html', account_email: 'reader@example.test', folder: 'inbox', id_mode: 'graph',
        attachments: [{
            id: 'main-inline', content_id: 'logo@main', content_type: 'image/png',
            inline_image_url: appOrigin + '/api/email/reader%40example.test/main-message/attachments/main-inline?method=graph&folder=inbox&inline=1'
        }],
        inline_image_urls: [
            appOrigin + '/api/email/reader%40example.test/other-message/attachments/main-inline?method=graph&folder=inbox&inline=1',
            remoteOrigin + '/api/email/reader%40example.test/main-message/attachments/main-inline?method=graph&folder=inbox&inline=1'
        ],
        body: '<img alt="remote" src="' + remoteOrigin + '/tracker/main?reader=one">' +
            '<img id="cid-image" alt="inline cid" src="cid:logo@main">' +
            '<img id="missing-cid" alt="missing cid" src="cid:unlisted@main">' +
            '<img id="other-message-image" alt="other message" src="' + appOrigin + '/api/email/reader%40example.test/other-message/attachments/main-inline?method=graph&folder=inbox&inline=1">' +
            '<img id="cid-srcset" alt="cid srcset" srcset="cid:logo@main 1x">' +
            '<div id="cid-background" style="width:8px;height:8px;background-image:url(cid:logo@main)"></div>' +
            '<table><tbody><tr><td id="cid-table-background" background="cid:logo@main"></td></tr></tbody></table>'
    };
    const trustedUrlResults = await page.evaluate(({ email, appOrigin, remoteOrigin }) => {
        const attachment = email.attachments[0];
        const valid = email.inline_image_urls[0].replace('/other-message/', '/main-message/');
        const otherMessage = email.inline_image_urls[0];
        const wrongOrigin = remoteOrigin + '/api/email/reader%40example.test/main-message/attachments/main-inline?method=graph&folder=inbox&inline=1';
        return {
            valid: validateEmailInlineAttachmentUrl(valid, email, email.account_email, email.id, attachment),
            otherMessage: validateEmailInlineAttachmentUrl(otherMessage, email, email.account_email, email.id, attachment),
            wrongOrigin: validateEmailInlineAttachmentUrl(wrongOrigin, email, email.account_email, email.id, attachment),
            returned: getTrustedEmailInlineImageUrls(email),
            expectedOrigin: appOrigin
        };
    }, { email: mainEmail, appOrigin, remoteOrigin });
    assert.equal(trustedUrlResults.valid, mainEmail.attachments[0].inline_image_url, 'the exact same-origin account/message/attachment path should be accepted');
    assert.equal(trustedUrlResults.otherMessage, '', 'a URL for another message should be rejected');
    assert.equal(trustedUrlResults.wrongOrigin, '', 'an attachment URL on another origin should be rejected');
    assert.ok(trustedUrlResults.returned.includes(trustedUrlResults.valid));
    await page.evaluate(email => window.renderEmailDetail(email), mainEmail);
    await page.waitForFunction(() => document.querySelector('#emailBodyFrame')?.contentWindow);
    await page.waitForTimeout(200);
    assert.deepEqual(remoteRequests, [], 'the main detail view should block external requests');
    assert.ok(inlineRequests.some(url => url.startsWith('/api/email/reader%40example.test/main-message/attachments/main-inline?')), 'the main detail view should retain only the exact authorized attachment URL');
    assert.equal(inlineRequests.some(url => url.includes('/other-message/')), false, 'an inline URL for another message must not be trusted');
    assert.equal(await page.locator('#emailBodyFrame').locator('xpath=preceding-sibling::*[1]').locator('button', { hasText: '仅本次加载' }).isVisible(), true);
    assert.match(await page.locator('#emailBodyFrame').evaluate(frame => frame.contentDocument.querySelector('#cid-image').getAttribute('src')), /api\/email\/reader%40example\.test\/main-message\/attachments\/main-inline/);
    assert.equal(await page.locator('#emailBodyFrame').evaluate(frame => frame.contentDocument.querySelector('#missing-cid').getAttribute('src')), null);
    assert.equal(await page.locator('#emailBodyFrame').evaluate(frame => frame.contentDocument.querySelector('#other-message-image').getAttribute('src')), null);
    assert.equal(await page.evaluate(({ email, url }) => getTrustedEmailInlineImageUrls(email).includes(url), { email: mainEmail, url: mainEmail.inline_image_urls[1] }), false, 'an external attachment URL must not be trusted');
    assert.match(await page.locator('#emailBodyFrame').evaluate(frame => frame.contentDocument.querySelector('#cid-srcset').getAttribute('srcset')), /api\/email\/reader%40example\.test\/main-message\/attachments\/main-inline/);
    assert.match(await page.locator('#emailBodyFrame').evaluate(frame => getComputedStyle(frame.contentDocument.querySelector('#cid-background')).backgroundImage), /api\/email\/reader%40example\.test\/main-message\/attachments\/main-inline/);
    assert.match(await page.locator('#emailBodyFrame').evaluate(frame => frame.contentDocument.querySelector('#cid-table-background').getAttribute('background')), /api\/email\/reader%40example\.test\/main-message\/attachments\/main-inline/);

    await page.evaluate(email => { window.setReaderTrustMode(true); window.renderEmailDetail(email); }, mainEmail);
    await page.waitForTimeout(200);
    assert.deepEqual(remoteRequests, [], 'trust mode must still block external images');
    const mainConsent = page.locator('#emailBodyFrame').locator('xpath=preceding-sibling::*[1]').locator('button', { hasText: '仅本次加载' });
    await mainConsent.click();
    await page.waitForFunction(() => document.querySelector('#emailBodyFrame')?.contentDocument?.querySelector('img[src*="/tracker/main"]')?.naturalWidth === 1);
    assert.equal(remoteRequests.length, 1);

    await page.evaluate(() => window.openFullscreenEmail());
    await page.waitForFunction(() => document.querySelector('#fullscreenEmailBodyFrame')?.contentWindow);
    assert.equal(await page.locator('#fullscreenEmailBodyFrame').locator('xpath=preceding-sibling::*[1]').locator('button', { hasText: '仅本次加载' }).count(), 0);
    await page.waitForFunction(async () => (await (await fetch('/request-count')).json()).count === 2);
    assert.equal(remoteRequests.length, 2, 'fullscreen should inherit the explicit consent for its cloned view');

    await page.evaluate(() => window.openFixtureHistoryPreview(0));
    await page.waitForFunction(() => document.querySelector('#composeHistoryPreviewFrame')?.contentWindow);
    await page.waitForFunction(() => document.querySelector('#composeHistoryPreviewFrame')?.contentDocument?.querySelector('img[src*="/api/email/"]')?.naturalWidth === 1);
    await page.waitForTimeout(150);
    assert.equal(remoteRequests.length, 2, 'the contact-history preview should block external images by default');
    assert.ok(inlineRequests.some(url => url.startsWith('/api/email/reader%40example.test/history-message/attachments/history-inline?')), 'the contact-history preview should retain its authorized inline attachment');
    const historyConsent = page.locator('#composeHistoryPreviewFrame').locator('xpath=preceding-sibling::*[1]').locator('button', { hasText: '仅本次加载' });
    await historyConsent.waitFor({ state: 'visible' });
    await historyConsent.click();
    await page.waitForFunction(async () => (await (await fetch('/request-count')).json()).count === 3);

    const shareFunctions = [
        '(() => {',
        "const token = 'fixture-share-token';",
        "let currentMethod = 'graph';",
        "let currentFolder = 'inbox';",
        sharedRenderSource,
        'window.renderFixtureSharedBody = renderSharedEmailBody;',
        '})();'
    ].join('\n');
    await page.addScriptTag({ content: shareFunctions });
    const shareEmail = {
        id: 'shared-message', id_mode: 'graph', folder: 'inbox', body_type: 'html',
        body: '<img alt="shared tracker" src="' + remoteOrigin + '/tracker/share?reader=two"><img alt="cid" src="cid:logo@share">',
        attachments: [{ id: 'inline-one', content_id: 'logo@share', content_type: 'image/png' }]
    };
    await page.evaluate(email => {
        const iframe = document.createElement('iframe');
        iframe.id = 'shared-reader';
        iframe.setAttribute('sandbox', 'allow-same-origin allow-popups');
        document.querySelector('#shareBody').appendChild(iframe);
        window.renderFixtureSharedBody(iframe, email);
    }, shareEmail);
    await page.waitForTimeout(200);
    assert.deepEqual(remoteRequests, ['/tracker/main?reader=one', '/tracker/main?reader=one', '/tracker/history']);
    assert.ok(inlineRequests.some(url => url.includes('/api/share/email/fixture-share-token/email/shared-message/attachments/inline-one')));
    const shareConsent = page.locator('#shared-reader').locator('xpath=preceding-sibling::*[1]').locator('button', { hasText: '仅本次加载' });
    await shareConsent.waitFor({ state: 'visible' });
    await shareConsent.click();
    await page.waitForFunction(() => document.querySelector('#shared-reader')?.contentDocument?.querySelector('img[src*="/tracker/share"]')?.naturalWidth === 1);
    assert.deepEqual(remoteRequests, ['/tracker/main?reader=one', '/tracker/main?reader=one', '/tracker/history', '/tracker/share?reader=two']);
    assert.ok(remoteReferers.every(referer => referer === null), 'all app and share reader image requests must omit Referer');
});

test('browser extension normal and temporary readers use the shared helper under extension CSP', {
    skip: browserAvailable ? false : 'Playwright Chromium is unavailable in this environment',
    timeout: 30000
}, async t => {
    const remoteRequests = [];
    const remoteReferers = [];
    const attachmentRequests = [];
    const remoteServer = createServer((request, response) => {
        remoteRequests.push(request.url);
        remoteReferers.push(request.headers.referer || null);
        response.writeHead(200, { 'Content-Type': 'image/png' });
        response.end(pixel);
    });
    const remotePort = await listen(remoteServer);
    const remoteOrigin = 'http://127.0.0.1:' + remotePort;
    let extensionHarness = '';
    const extensionCsp = JSON.parse(fs.readFileSync(path.join(__dirname, '../browser-extension/manifest.json'), 'utf8')).content_security_policy.extension_pages;
    const appServer = createServer((request, response) => {
        response.setHeader('Content-Security-Policy', extensionCsp);
        if (request.url === '/mail-privacy.js') {
            response.writeHead(200, { 'Content-Type': 'text/javascript; charset=utf-8' });
            response.end(fs.readFileSync(helperPath));
            return;
        }
        if (request.url === '/extension-harness.js') {
            response.writeHead(200, { 'Content-Type': 'text/javascript; charset=utf-8' });
            response.end(extensionHarness);
            return;
        }
        if (request.url === '/request-count') {
            response.writeHead(200, { 'Content-Type': 'application/json' });
            response.end(JSON.stringify({ count: remoteRequests.length }));
            return;
        }
        if (request.url.startsWith('/api/email/')) {
            attachmentRequests.push(request.url);
            response.writeHead(200, { 'Content-Type': 'image/png' });
            response.end(pixel);
            return;
        }
        response.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        response.end('<!doctype html><meta charset="utf-8"><main id="extension-normal"></main><main id="extension-temporary"></main>');
    });
    const appPort = await listen(appServer);
    const appOrigin = 'http://127.0.0.1:' + appPort;
    extensionHarness = [
        'const inlineImageMimeTypes = new Set(["image/avif", "image/bmp", "image/gif", "image/jpeg", "image/png", "image/webp"]);',
        'const Api = { trimUrl: value => String(value || "").replace(/\\/+$/, ""), apiBlobRequest: async (_config, path) => { const response = await fetch(path); if (!response.ok) throw new Error("fixture attachment request failed"); return response.blob(); } };',
        'function getEl(id) { return document.getElementById(id); }',
        'function encodePath(value) { return encodeURIComponent(String(value ?? "")); }',
        'function queryString(params) { const query = new URLSearchParams(); Object.entries(params || {}).forEach(([key, value]) => { if (value !== undefined && value !== null && String(value) !== "") query.set(key, String(value)); }); return query.toString(); }',
        'function pathWithQuery(path, params) { const query = new URLSearchParams(); Object.entries(params || {}).forEach(([key, value]) => { if (value !== undefined && value !== null && String(value) !== "") query.set(key, String(value)); }); const value = query.toString(); return value ? `${path}?${value}` : path; }',
        'let inlineImageRenderSequence = 0;',
        extensionBodyRendererSource,
        'window.renderExtensionBody = (targetId, email, context) => renderBodyContent({ serverUrl: window.fixtureServerUrl }, targetId, email, context);',
        'window.fixtureServerUrl = location.origin;'
    ].join('\n');
    let browser;

    t.after(async () => {
        if (browser) await browser.close();
        await close(appServer);
        await close(remoteServer);
    });

    browser = await chromium.launch({ headless: true });
    const page = await browser.newPage();
    await page.goto(appOrigin);
    await page.addScriptTag({ url: appOrigin + '/mail-privacy.js' });
    await page.addScriptTag({ url: appOrigin + '/extension-harness.js' });

    const normalEmail = {
        id: 'extension-normal-message',
        body_type: 'html',
        body: '<img alt="remote" src="' + remoteOrigin + '/tracker/extension-normal"><div id="extension-css" style="width:8px;height:8px;background-image:url(' + remoteOrigin + '/tracker/extension-background)"></div><img id="extension-cid" alt="cid" src="cid:logo@extension">',
        attachments: [
            { id: 'extension-image', content_id: 'logo@extension', content_type: 'image/png' },
            { id: 'unused-image', content_id: 'not-referenced@extension', content_type: 'image/png' }
        ]
    };
    await page.evaluate(email => window.renderExtensionBody('extension-normal', email, {
        type: 'normal', email: 'reader@example.test', item: { id: email.id }, folder: 'inbox', method: 'graph'
    }), normalEmail);
    const normalFrame = page.frameLocator('#extension-normal iframe');
    await normalFrame.locator('#extension-cid').waitFor();
    await assertLoadedImage(normalFrame.locator('#extension-cid'), 'a normal extension CID should render under the extension page CSP');
    assert.deepEqual(remoteRequests, [], 'the extension normal-mail view should block external images by default');
    assert.equal(attachmentRequests.length, 1, 'a normal-mail CID should be fetched from the authenticated attachment API');
    assert.match(attachmentRequests[0], /extension-normal-message\/attachments\/extension-image\?/);
    assert.equal(await normalFrame.locator('#extension-cid').evaluate(image => image.src.startsWith('data:image/png;base64,')), true, 'the extension CSP should permit the CID data URL inside srcdoc');
    const normalNotice = page.locator('#extension-normal .mail-privacy-notice button', { hasText: '仅本次加载' });
    await normalNotice.waitFor({ state: 'visible' });
    await normalNotice.click();
    await assertLoadedImage(normalFrame.locator('img[src*="/tracker/extension-normal"]'), 'explicit extension consent should load the external image');
    await normalFrame.locator('#extension-css').evaluate(element => getComputedStyle(element).backgroundImage.includes('/tracker/extension-background'));
    await page.waitForFunction(async () => (await (await fetch('/request-count')).json()).count === 2);
    assert.deepEqual([...remoteRequests].sort(), ['/tracker/extension-background', '/tracker/extension-normal']);
    assert.ok(remoteReferers.every(referer => referer === null), 'extension img and CSS image requests must omit Referer after consent');

    const temporaryEmail = {
        id: 'extension-temporary-message',
        body_type: 'html',
        body: '<img alt="remote" src="' + remoteOrigin + '/tracker/extension-temporary"><img id="temporary-cid" alt="cid" src="cid:logo@temporary">',
        attachments: [{ id: 'temporary-image', content_id: 'logo@temporary', content_type: 'image/png' }]
    };
    await page.evaluate(email => window.renderExtensionBody('extension-temporary', email, {
        type: 'temp', email: 'temporary@example.test', item: { id: email.id }, folder: 'inbox', method: 'graph'
    }), temporaryEmail);
    const temporaryFrame = page.frameLocator('#extension-temporary iframe');
    await temporaryFrame.locator('#temporary-cid').waitFor();
    await page.waitForTimeout(150);
    assert.deepEqual([...remoteRequests].sort(), ['/tracker/extension-background', '/tracker/extension-normal'], 'the temporary-mail view should start with its own blocked state');
    assert.equal(attachmentRequests.length, 1, 'temporary-mail rendering should not fetch normal-mail attachments');
    assert.equal(await temporaryFrame.locator('#temporary-cid').getAttribute('src'), null);
    const temporaryNotice = page.locator('#extension-temporary .mail-privacy-notice button', { hasText: '仅本次加载' });
    await temporaryNotice.waitFor({ state: 'visible' });
    await temporaryNotice.click();
    await assertLoadedImage(temporaryFrame.locator('img[src*="/tracker/extension-temporary"]'), 'temporary-view consent should load its external image');
    await page.waitForFunction(async () => (await (await fetch('/request-count')).json()).count === 3);
    assert.deepEqual([...remoteRequests].sort(), ['/tracker/extension-background', '/tracker/extension-normal', '/tracker/extension-temporary']);
    assert.ok(remoteReferers.every(referer => referer === null));
});
