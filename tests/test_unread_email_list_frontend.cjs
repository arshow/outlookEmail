const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '../static/js/index/05-emails.js'), 'utf8');
const core = fs.readFileSync(path.join(__dirname, '../static/js/index/01-core.js'), 'utf8');
const switchFilter = core.slice(core.indexOf('function switchEmailStatusFilter('), core.indexOf('function syncEmailStatusFilterUI('));

function setup(listSource, secondId = 'second') {
    const list = { dataset: {}, addEventListener() {} };
    const elements = {
        emailList: list,
        emailDetail: {},
        emailDetailToolbar: { style: {} },
        trustEmailCheckbox: {}
    };
    const requests = [];
    const unreadDeltas = [];
    const messages = [{
        id: 'first', subject: 'Test first', is_read: false, account_id: 1, account_email: 'a@example.com'
    }, {
        id: secondId, subject: 'Test second', is_read: false, account_id: 2, account_email: 'b@example.com'
    }];
    const context = vm.createContext({
        document: {
            getElementById: id => elements[id], querySelector: () => null, querySelectorAll: () => []
        },
        window: { addEventListener() {} },
        listSource, messages, console, URLSearchParams,
        currentEmails: listSource === 'current' ? messages : [],
        currentAccount: 'a@example.com', currentFolder: 'inbox', currentEmailStatusFilter: 'unread',
        currentMethod: 'graph', currentEmailId: null, currentEmailDetail: null,
        isTempEmailGroup: false, isTrustedMode: false, EMAIL_DETAIL_REQUEST_TIMEOUT_MS: 1000,
        emailListCache: {}, isAggregatedInboxMode: () => true,
        getAggregatedInboxCacheAccountKey: () => 'aggregated', escapeHtml: String, formatDate: () => '',
        renderEmptyStateMarkup: () => '', getFolderDisplayName: String, showMobileEmailDetail() {},
        adjustAccountUnreadCount: (accountId, delta) => unreadDeltas.push([accountId, delta]),
        fetch: async (url, options) => {
            requests.push([url, JSON.parse(options.body)]);
            return { json: async () => ({ success: true, success_count: 1 }) };
        },
        fetchWithTimeout: async () => ({ json: async () => ({ success: true, email: { id: 'first' } }) })
    });
    vm.runInContext(source, context);
    vm.runInContext(switchFilter, context);
    vm.runInContext(`
        updateEmailBatchActionBar = () => {};
        getRemoteMailboxMethodFallback = () => 'graph';
        getCurrentEmailRemoteActionMethod = () => 'graph';
        updateTrustToggleState = () => {};
        renderEmailDetail = () => {};
        if (listSource === 'override') statusFilterOverrideEmails = messages;
        if (listSource === 'search') {
            currentEmailKeyword = 'test';
            keywordSearchEmails = messages;
        }
        renderEmailList(currentEmails);
    `, context);
    return { context, list, messages, requests, unreadDeltas };
}

for (const listSource of ['current', 'override', 'search']) {
    test(`opening an unread message keeps its row and removes its unread dot (${listSource})`, async () => {
        const { context, list, messages, requests, unreadDeltas } = setup(listSource);
        assert.equal(list.innerHTML.match(/email-unread-dot/g)?.length, 2);

        await vm.runInContext("selectEmail('first', 0, getEmailSelectionKey(messages[0]))", context);

        assert.equal(messages[0].is_read, true);
        assert.deepEqual(unreadDeltas, [[1, -1]]);
        assert.equal(requests[0][0], '/api/emails/mark-read');
        assert.equal(requests[0][1].is_read, true);
        assert.match(list.innerHTML, /class="email-item\s+active\s+"\s+data-email-id="first"/);
        assert.match(list.innerHTML, /data-email-id="first"[\s\S]+data-email-id="second"/);
        assert.equal(list.innerHTML.match(/email-unread-dot/g)?.length, 1);

        vm.runInContext("switchEmailStatusFilter('read'); switchEmailStatusFilter('unread')", context);
        assert.doesNotMatch(list.innerHTML, /data-email-id="first"/);
    });
}

test('an explicit mark as read removes the row from the unread list', async () => {
    const { context, list } = setup('current');
    await vm.runInContext('requestMarkEmailsAsRead([messages[0]], { silent: true })', context);
    assert.doesNotMatch(list.innerHTML, /data-email-id="first"/);
    assert.match(list.innerHTML, /data-email-id="second"/);
});

test('opening a message with the same ID in another account only marks the clicked row', async () => {
    const { context, list, messages, requests, unreadDeltas } = setup('current', 'first');
    await vm.runInContext("selectEmail('first', 1, getEmailSelectionKey(messages[1]))", context);

    assert.equal(messages[0].is_read, false);
    assert.equal(messages[1].is_read, true);
    assert.equal(requests[0][1].email, 'b@example.com');
    assert.deepEqual(unreadDeltas, [[2, -1]]);
    assert.equal(list.innerHTML.match(/email-unread-dot/g)?.length, 1);
});
