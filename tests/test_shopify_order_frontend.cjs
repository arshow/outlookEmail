const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '../static/js/index/05-emails.js'), 'utf8');
const styles = fs.readFileSync(path.join(__dirname, '../static/css/index/05-email-content.css'), 'utf8');
const helperStart = source.indexOf('function isSelfCopyEmail(');
const helperEnd = source.indexOf('function isEmailUnread(');
const context = vm.createContext({});
vm.runInContext(source.slice(helperStart, helperEnd), context);

test('Shopify order badge follows the is_shopify_order field', () => {
    for (const value of [true, 1, '1', 'true', ' YES ']) {
        assert.equal(vm.runInContext(`isShopifyOrderEmail({ is_shopify_order: ${JSON.stringify(value)} })`, context), true);
    }
    for (const value of [false, 0, '0', 'false', '', null, undefined]) {
        const input = value === undefined ? '{}' : `{ is_shopify_order: ${JSON.stringify(value)} }`;
        assert.equal(vm.runInContext(`isShopifyOrderEmail(${input})`, context), false);
    }
    assert.equal(vm.runInContext('isShopifyOrderEmail(null)', context), false);
    assert.match(vm.runInContext('renderShopifyOrderBadge()', context), /Shopify 订单/);
});

test('Shopify order badge is rendered in the list and both detail layouts', () => {
    const insertion = '${isShopifyOrderEmail(email) ? renderShopifyOrderBadge() : \'\'}';
    assert.equal(source.split(insertion).length - 1, 3);
    assert.match(styles, /\.email-shopify-order-badge\s*\{/);
});
