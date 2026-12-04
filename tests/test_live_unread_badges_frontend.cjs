const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const groups = fs.readFileSync(path.join(__dirname, '../static/js/index/02-groups.js'), 'utf8');
const badges = groups.slice(groups.indexOf('function renderAccountUnreadBadge('), groups.indexOf('function handleAccountItemClick('));
const emails = fs.readFileSync(path.join(__dirname, '../static/js/index/05-emails.js'), 'utf8');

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
