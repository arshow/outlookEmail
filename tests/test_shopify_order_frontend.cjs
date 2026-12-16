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
const core = fs.readFileSync(path.join(__dirname, '../static/js/index/01-core.js'), 'utf8');
vm.runInContext(core.slice(core.indexOf('function escapeHtml('), core.indexOf('function hashStringToHue(')), context);

test('Order details show each item and escape untrusted mail content', () => {
    const order = { total: '€33,90 EUR', items: ['A & B', '<img src=x>'], address: '1 Main <Street>' };
    assert.equal(context.renderShopifyOrderSummary({shopify_order: order}), '');
    const email = {is_shopify_order: true, shopify_order: order};
    const result = context.renderShopifyOrderSummary(email);
    assert.match(result, /€33,90 EUR/);
    assert.match(result, /<li>A &amp; B<\/li><li>&lt;img src=x&gt;<\/li>/);
    assert.match(result, /1 Main &lt;Street&gt;/);
    email.shopify_order = {total: '', items: [], address: ''};
    assert.equal(context.renderShopifyOrderSummary(email).split('未提取').length - 1, 3);
});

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
