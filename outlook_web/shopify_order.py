"""Recognize Shopify merchant new-order mail and extract its order summary."""

import html
import re
from html.parser import HTMLParser

from outlook_web.mail_reply_address import extract_first_email_address


def is_shopify_order(item):
    subject = str(item.get('subject') or '').strip()
    if not re.fullmatch(r'\[[^\]]+\]\s+Order\s+\S+\s+placed by\s+.+', subject, re.I):
        return False
    sender = item.get('sender_email') or item.get('from') or item.get('sender')
    return bool(re.fullmatch(r'store\+\d+@t\.shopifyemail\.com', extract_first_email_address(sender)))


class _OrderParser(HTMLParser):
    fields = {'order-list__product-description-cell', 'subtotal-line__title',
              'subtotal-line__value', 'shipping-address'}

    def __init__(self):
        super().__init__()
        self.items = []
        self.address = self.total = self.label = ''
        self.field = self.tag = ''
        self.parts = []

    def handle_starttag(self, tag, attrs):
        if not self.field:
            classes = (dict(attrs).get('class') or '').split()
            for name in classes:
                if name in self.fields:
                    self.field, self.tag = name, tag
                    self.parts = []
                    break

    def handle_data(self, data):
        if self.field:
            self.parts.append(data)

    def handle_endtag(self, tag):
        if tag != self.tag:
            return
        text = ' '.join(' '.join(self.parts).split())
        if self.field == 'order-list__product-description-cell' and text:
            self.items.append(text)
        elif self.field == 'shipping-address':
            self.address = text
        elif self.field == 'subtotal-line__title':
            self.label = text.rstrip(':').lower()
        elif self.field == 'subtotal-line__value':
            if self.label == 'total':
                self.total = text
            self.label = ''
        self.field = self.tag = ''


def _escaped(text, limit):
    value = html.escape(str(text), quote=False)
    if len(value) <= limit:
        return value
    return re.sub(r'&[^;]*$', '', value[:limit - 1]) + '…'


def extract_shopify_order_details(detail):
    order = _OrderParser()
    try:
        order.feed(detail.get('body') or '')
        order.close()
    except (AssertionError, ValueError):
        # Malformed HTML declarations must not prevent the email itself loading.
        order = _OrderParser()
    return {
        'total': order.total,
        'items': order.items,
        'address': order.address,
    }


def shopify_telegram_text(account, detail, body_text):
    order = extract_shopify_order_details(detail)
    items = '\n'.join(f'• {item}' for item in order['items'])
    account_label = ' '.join(filter(None, (account.get('remark'), account.get('email'))))
    header = (
        '🛒 <b>Shopify 新订单</b>\n'
        f'邮件标题：{_escaped(detail["subject"], 400)}\n'
        f'订单金额：<b>{_escaped(order["total"] or "未提取", 100)}</b>\n'
        f'订单明细：\n{_escaped(items or "未提取", 1500)}\n'
        f'收货地址：{_escaped(order["address"] or "未提取", 500)}\n\n'
        '<b>邮件原文</b>\n'
        f'账号：{_escaped(account_label, 250)}\n'
        f'发件人：{_escaped(detail.get("from") or "", 250)}\n'
        f'时间：{_escaped(detail.get("date") or "", 80)}\n\n'
    )
    body = ' '.join(html.unescape(body_text).replace('\u200c', '').split())
    return header + _escaped(body, 4000 - len(header))
