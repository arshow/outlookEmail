import importlib
import os
import tempfile
import unittest
from unittest.mock import patch


os.environ.setdefault('SECRET_KEY', 'test-secret-key')
os.environ['DATABASE_PATH'] = os.path.join(tempfile.mkdtemp(prefix='source-forwarding-'), 'test.db')
web_outlook_app = importlib.import_module('web_outlook_app')


class SourceForwardingRuleTests(unittest.TestCase):
    def setUp(self):
        self.app = web_outlook_app.app
        self.app.config['TESTING'] = True
        self.app.config['WTF_CSRF_ENABLED'] = False
        with self.app.app_context():
            web_outlook_app.init_db()
            db = web_outlook_app.get_db()
            db.execute('DELETE FROM forwarding_policy_channels')
            db.execute('DELETE FROM forwarding_policies')
            db.execute('DELETE FROM notification_channels')
            db.execute("DELETE FROM settings WHERE key LIKE 'source_forwarding%'")
            db.execute("DELETE FROM accounts")
            db.commit()
            web_outlook_app.add_account(
                'rule@example.com', 'secret', account_type='imap', provider='custom',
                imap_host='imap.example.com', imap_password='secret', forward_enabled=True,
            )
            web_outlook_app.set_setting('email_forward_recipient', 'dest@example.com')
            web_outlook_app.set_setting('smtp_host', 'smtp.example.com')
            web_outlook_app.set_setting('smtp_port', '465')
            web_outlook_app.set_setting('forward_channels', 'smtp')
            web_outlook_app.forwarding_store.init_schema(
                db, web_outlook_app.encrypt_data, web_outlook_app.decrypt_data,
            )
            db.commit()

    def test_enabled_account_migrates_to_its_own_rule(self):
        with self.app.app_context():
            account = web_outlook_app.get_account_by_email('rule@example.com')
            route = web_outlook_app.forwarding_store.resolve_policy(
                web_outlook_app.get_db(), account_id=account['id'],
            )
        self.assertEqual(route['mode'], 'custom')
        self.assertEqual(route['path'][0]['scope_type'], 'account')
        self.assertEqual([item['type'] for item in route['channels']], ['smtp'])

    def test_keyword_and_sender_must_both_match(self):
        detail = {
            'subject': '验证码 123456',
            'from': 'Alerts <notify@shop.example>',
            'body': '您的验证码是 123456',
            'body_type': 'text',
        }
        route = {'keywords': '验证码', 'senders': 'notify@shop.example'}
        self.assertTrue(web_outlook_app.forward_email_matches_policy(detail, route))
        self.assertFalse(web_outlook_app.forward_email_matches_policy(
            {**detail, 'from': 'other@shop.example'}, route,
        ))
        self.assertFalse(web_outlook_app.forward_email_matches_policy(
            {**detail, 'subject': '订单发货', 'body': '包裹已发出'}, route,
        ))

    def test_group_rule_is_used_when_account_has_no_rule(self):
        with self.app.app_context():
            db = web_outlook_app.get_db()
            account = web_outlook_app.get_account_by_email('rule@example.com')
            db.execute("DELETE FROM forwarding_policies WHERE scope_type='account'")
            channel_id = db.execute("SELECT id FROM notification_channels WHERE legacy_key='smtp'").fetchone()['id']
            web_outlook_app.forwarding_store.save_policy(db, {
                'scope_type': 'group',
                'scope_id': account['group_id'],
                'mode': 'custom',
                'channel_ids': [channel_id],
                'keywords': '发票',
            })
            db.commit()
            route = web_outlook_app.forwarding_store.resolve_policy(db, account_id=account['id'])
        self.assertEqual(route['mode'], 'custom')
        self.assertEqual(route['keywords'], '发票')
        self.assertEqual(route['path'][0]['mode'], 'inherit')
        self.assertEqual(route['path'][1]['scope_type'], 'group')

    def test_shopify_summary_only_goes_to_telegram(self):
        detail = {
            'subject': '[A & B] Order OC#123 placed by A Buyer',
            'from': 'Store <store+1234@t.shopifyemail.com>',
            'body_type': 'html',
            'body': """
                <p>New order created</p>
                <table><tr><td class="order-list__product-description-cell">
                <span>Red &amp; Blue</span><br>€10,00 × 2<br>XL • SKU: SH1</td></tr>
                <tr><td class="order-list__product-description-cell">Hat × 1</td></tr>
                <tr><td class="subtotal-line__title">Subtotal</td>
                <td class="subtotal-line__value">€30,00</td></tr>
                <tr><td class="subtotal-line__title"><span>Total</span></td>
                <td class="subtotal-line__value"><strong>€33,90</strong> EUR</td></tr></table>
                <p class="shipping-address">A Buyer<br>1 Test Street<br>Italy</p>
                <p>Shopify footer</p>
            """,
        }
        payload = web_outlook_app.build_forward_payload({'email': 'test@example.com'}, detail)
        with patch.object(web_outlook_app.forwarding_store, 'decode_config', return_value={}), \
                patch.object(web_outlook_app, 'send_forward_telegram') as tg, \
                patch.object(web_outlook_app, 'send_forward_wecom') as wecom:
            web_outlook_app.send_notification_instance({'type': 'telegram'}, payload)
            web_outlook_app.send_notification_instance({'type': 'wecom'}, payload)
        summary, body = tg.call_args.args[0].split('<b>邮件原文</b>')
        for value in ('[A &amp; B] Order OC#123', '€33,90 EUR', 'Red &amp; Blue',
                      '€10,00 × 2', 'XL • SKU: SH1', 'Hat × 1', 'A Buyer 1 Test Street Italy'):
            self.assertIn(value, summary)
        self.assertNotIn('€30,00', summary)
        self.assertNotIn('Shopify footer', summary)
        self.assertIn('Shopify footer', body)
        self.assertIn('新邮件转发', wecom.call_args.args[0])
        self.assertNotIn('订单金额', wecom.call_args.args[0])

    def test_shopify_order_missing_fields_and_long_body(self):
        detail = {'from': 'store+123@t.shopifyemail.com', 'subject': '[Test] Order #1 placed by A',
                  'body': 'New order created ' + '&' * 5000}
        text = web_outlook_app.build_forward_payload({}, detail)[3]
        self.assertIn('未提取', text)
        self.assertIn('New order created', text)
        self.assertLessEqual(len(text), 4000)
        self.assertTrue(text.endswith('&amp;…'))
        malformed = {**detail, 'body': '<![unknown]>Original message'}
        self.assertIn('Original message', web_outlook_app.build_forward_payload({}, malformed)[3])
        for change in ({'from': 'buyer@example.com'}, {'subject': 'Re: ' + detail['subject']},
                       {'subject': 'New customer message on December 15'}):
            regular = web_outlook_app.build_forward_payload({}, {**detail, **change})[3]
            self.assertIn('新邮件转发', regular)
            self.assertNotIn('订单金额', regular)

    def test_named_telegram_channel_sends_html(self):
        captured = {}

        class Response:
            ok = True

        def capture(url, json=None, **kwargs):
            captured['url'] = url
            captured['json'] = json
            return Response()

        with patch.object(web_outlook_app, 'post_with_proxy_fallback', side_effect=capture):
            sent = web_outlook_app.send_forward_telegram_with_config(
                {'bot_token': 'token', 'chat_id': '100', 'topic_id': '', 'proxy_url': ''},
                '<b>【HS_310 UK T5】</b>\n新邮件转发',
            )

        self.assertTrue(sent)
        self.assertEqual(captured['json']['parse_mode'], 'HTML')
        self.assertIn('<b>【HS_310 UK T5】</b>', captured['json']['text'])


if __name__ == '__main__':
    unittest.main()
