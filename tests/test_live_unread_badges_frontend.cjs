const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const groups = fs.readFileSync(path.join(__dirname, '../static/js/index/02-groups.js'), 'utf8');
const badges = groups.slice(groups.indexOf('function renderAccountUnreadBadge('), groups.indexOf('function handleAccountItemClick('));
const emails = fs.readFileSync(path.join(__dirname, '../static/js/index/05-emails.js'), 'utf8');
const accounts = fs.readFileSync(path.join(__dirname, '../static/js/index/04-accounts.js'), 'utf8');

function row() {
    const title = {
        badge: null,
        querySelector: () => title.badge,
        insertAdjacentHTML(_position, html) {
            title.badge = {
                textContent: html.match(/>([\d+]+)<\/span>/)[1],
                setAttribute() {},
                remove() { title.badge = null; }
            };
        }
    };
    return { title, querySelector: () => title };
}

test('SSE keeps account and aggregate badges current with no cached group or selected mailbox', () => {
    const accountRow = row();
    const aggregateRow = row();
    const account = { id: 1, group_id: 10, aggregated_inbox_enabled: true, unread_count: 2 };
    let stream;
    const context = vm.createContext({
        document: {
            querySelector(selector) {
                if (selector.includes('.aggregated-inbox-account-item')) return aggregateRow;
                if (selector.includes('data-account-id="1"')) return accountRow;
                return null;
            }
        },
        window: { addEventListener() {} }, EventSource: class { constructor() { stream = this; } },
        isNormalMailLocalRetentionEnabled: () => true,
        escapeHtml: String, accountsCache: {}, currentAccountListSource: [account],
        getGroupDescendantIds: groupId => groupId === 10 ? [11] : [],
        currentGroupId: 10, currentAccount: null, isTempEmailGroup: false,
    });
    vm.runInContext(badges, context);
    vm.runInContext(emails, context);
    vm.runInContext('startInboxDiscoveryEventSource()', context);
    const send = (accounts, replace = false) => stream.onmessage({
        data: JSON.stringify({ type: 'unread_counts', accounts, replace })
    });

    send([
        { ...account, unread_count: 3 },
        { id: 2, group_id: 11, aggregated_inbox_enabled: 1, unread_count: 4 },
        { id: 3, group_id: 20, aggregated_inbox_enabled: 1, unread_count: 8 },
        { id: 4, group_id: 10, aggregated_inbox_enabled: 0, unread_count: 2 },
        { id: 5, group_id: 10, aggregated_inbox_enabled: 1, status: 'inactive', unread_count: 6 }
    ], true);
    assert.equal(account.unread_count, 3);
    assert.equal(accountRow.title.badge.textContent, '3');
    assert.equal(aggregateRow.title.badge.textContent, '7');

    vm.runInContext('adjustAccountUnreadCount(1, -1)', context);
    assert.equal(accountRow.title.badge.textContent, '2');
    assert.equal(aggregateRow.title.badge.textContent, '6');

    send([{ ...account, unread_count: 0 }]);
    assert.equal(accountRow.title.badge, null);
    assert.equal(aggregateRow.title.badge.textContent, '4');

    send([{ ...account, unread_count: 0 }], true);
    assert.equal(aggregateRow.title.badge, null);
});

test('opening cached local mailboxes reloads persisted mail without refreshing the browser', async t => {
    for (const aggregated of [false, true]) {
        await t.test(aggregated ? 'aggregated inbox' : 'single mailbox', async () => {
            const email = aggregated ? 'aggregate' : 'reader@example.test';
            const requests = [];
            const cache = { emails: [{ id: 'older' }], local_retention: true };
            const item = { textContent: '', innerHTML: '', classList: { add() {}, toggle() {} }, style: {} };
            const context = vm.createContext({
                AGGREGATED_INBOX_ACCOUNT_KEY: 'aggregate',
                currentAccount: email, currentFolder: 'all', isTempEmailGroup: false,
                aggregatedInboxGroupId: 10, isAggregatedInbox: aggregated,
                currentGroupId: 10, currentMethod: aggregated ? 'aggregated' : 'local',
                currentEmailId: null, currentEmailDetail: null, currentEmailStatusFilter: 'all',
                currentEmails: [], currentSkip: 0, hasMoreEmails: false,
                emailListCache: {}, selectedEmailIds: new Set(), URLSearchParams,
                document: {
                    getElementById: () => item, querySelectorAll: () => [], querySelector: () => null,
                },
                window: { addEventListener() {} },
                isNormalMailLocalRetentionEnabled: () => true,
                isNormalMailRetentionCache: entry => entry.local_retention,
                shouldHydrateEmailListFromLocalRetention: entry => !entry.local_retention,
                getAggregatedInboxCacheAccountKey: () => 'aggregate:10',
                isAggregatedInboxMode: () => aggregated,
                getEmailListCacheEntry: () => cache,
                applyEmailListCache: entry => { context.currentEmails = entry.emails; },
                getEmailFetchTop: () => 10,
                closeMobilePanels() {},
                updateMobileContext() {}, updateEmailCountDisplay() {},
                EMAIL_LIST_REQUEST_TIMEOUT_MS: 1000,
                fetchWithTimeout: async (url, options) => {
                    requests.push({ url, options });
                    return { json: async () => ({ success: true, emails: [{ id: 'newest' }] }) };
                },
            });
            vm.runInContext(emails, context);
            vm.runInContext(`
                showEmailList = hideNewMailNotice = setMailSyncStatus = setEmailListLoadingState =
                    updateEmailBatchActionBar = () => {};
                resolveEmailListKeyword = () => '';
                applyEmailListResponse = (_key, data) => { currentEmails = data.emails; };
                const actualLoadEmails = loadEmails;
                let mailboxLoad;
                loadEmails = (...args) => { mailboxLoad = actualLoadEmails(...args); };
            `, context);
            vm.runInContext(accounts, context);
            vm.runInContext(aggregated ? 'selectAggregatedInbox(null, 10)' : 'selectAccount(currentAccount)', context);
            assert.equal(context.currentEmails[0].id, 'older');
            await vm.runInContext('mailboxLoad', context);
            assert.equal(requests.length, 1);
            const url = new URL(requests[0].url, 'https://app.example.test');
            assert.equal(url.searchParams.get('source'), 'local');
            assert.equal(requests[0].options.cache, 'no-store');
            if (aggregated) {
                assert.equal(url.pathname, '/api/emails/aggregated');
                assert.equal(url.searchParams.get('group_id'), '10');
            } else {
                assert.ok(url.pathname.includes('reader%40'));
            }
            assert.equal(context.currentEmails[0].id, 'newest');

            let finishRequest;
            context.fetchWithTimeout = () => new Promise(resolve => { finishRequest = resolve; });
            vm.runInContext('loadEmails(currentAccount)', context);
            const pending = vm.runInContext('mailboxLoad', context);
            vm.runInContext('beginMailboxViewChange(); currentEmails = [{ id: "other-view" }];', context);
            finishRequest({ json: async () => ({ success: true, emails: [{ id: 'late-result' }] }) });
            await pending;
            assert.equal(context.currentEmails[0].id, 'other-view');
        });
    }
});
