import json
import shutil
import subprocess
import unittest
from pathlib import Path


ROOT_DIR = Path(__file__).resolve().parents[1]
EXTRACT_JS = ROOT_DIR / 'static' / 'js' / 'customer-email-extract.js'
NODE = shutil.which('node')


def run_case(payload):
    script = """
const extract = require(process.argv[1]);
const payload = JSON.parse(process.argv[2]);
const result = extract.chooseReplyRecipients(payload);
process.stdout.write(JSON.stringify(result));
"""
    completed = subprocess.run(
        [NODE, '-e', script, str(EXTRACT_JS), json.dumps(payload)],
        check=True,
        capture_output=True,
        text=True,
    )
    return json.loads(completed.stdout)


@unittest.skipUnless(NODE, 'node is required to execute the extractor')
class CustomerEmailExtractTests(unittest.TestCase):
    def test_contact_form_keeps_field_and_body_addresses(self):
        result = run_case({
            'from': 'mailer@shopify.com',
            'accountEmails': ['marmaxogbor@hotmail.com'],
            'body': (
                "You received a new message from your online store's contact form. "
                "Country Code: GB Name: Linda Neesom Email: ljneesom55@hotmail.co.uk "
                "Phone: 447812923168 Body: I ordered one of your shirts.\n"
                "Email address ljneesom55@hotmail.co.uk\n"
                "Or lindaneesom@gmail.com"
            ),
        })

        self.assertEqual(
            result['to'],
            ['ljneesom55@hotmail.co.uk', 'lindaneesom@gmail.com'],
        )
        self.assertNotIn('mailer@shopify.com', [item['address'] for item in result['candidates']])

    def test_shopify_html_form_email_is_labeled(self):
        result = run_case({
            'from': 'mailer@shopify.com',
            'body': '<b>Email:</b> <pre>angelomarano1960@gmail.com</pre>',
        })

        self.assertEqual(result['to'], ['angelomarano1960@gmail.com'])

    def test_order_reply_keeps_sender_and_drops_shopify_relay(self):
        result = run_case({
            'from': 'Dawn <hotlipsdawn@googlemail.com>',
            'accountEmails': ['marmaxogbor@hotmail.com'],
            'body': (
                "When will I expect this item\n"
                "On Thu, 26 Nov 2026, 03:21 LunaBelley, "
                "<store+98113421576@t.shopifyemail.com> wrote:\n"
                "Thank you for your order"
            ),
        })

        self.assertEqual(result['to'], ['hotlipsdawn@googlemail.com'])
        addresses = [item['address'] for item in result['candidates']]
        self.assertNotIn('store+98113421576@t.shopifyemail.com', addresses)

    def test_masked_microsoft_address_is_ignored(self):
        result = run_case({
            'from': 'account-security-noreply@accountprotection.microsoft.com',
            'body': 'Thunderbird connected to the Microsoft account ma**r@hotmail.com.',
        })

        self.assertEqual(result['to'], [])
        self.assertEqual(result['candidates'], [])

    def test_self_copy_uses_quoted_customer(self):
        result = run_case({
            'from': 'marmaxogbor@hotmail.com',
            'accountEmails': ['marmaxogbor@hotmail.com'],
            'body': (
                "Good afternoon, your cap is in production.\n"
                "----- Original Message -----\n"
                "From: angelahumphries60@gmail.com\n"
                "Subject: Dj purple cap"
            ),
        })

        self.assertEqual(result['to'], ['angelahumphries60@gmail.com'])


class CustomerEmailComposeUiTests(unittest.TestCase):
    def test_reply_page_shows_customer_email_choices(self):
        compose = (ROOT_DIR / 'static' / 'js' / 'index' / '13-compose.js').read_text(encoding='utf-8')
        html = (ROOT_DIR / 'templates' / 'partials' / 'index' / 'dialogs-primary.html').read_text(encoding='utf-8')
        index = (ROOT_DIR / 'templates' / 'index.html').read_text(encoding='utf-8')

        self.assertIn('function renderComposeCustomerEmailChoices', compose)
        self.assertIn('chooseComposeCustomerRecipients(detail)', compose)
        self.assertIn('let toList = replyTo ? [replyTo] : [];', compose)
        self.assertNotIn('customerRecipients.to', compose)
        self.assertNotIn('已填入收件人', compose)
        self.assertIn('function lookupComposeCustomerOrders', compose)
        self.assertIn('function insertComposeOrderBackground', compose)
        self.assertIn('data-order-insert="1"', compose)
        self.assertIn('【订单背景】', compose)
        self.assertIn('/api/ai/orders?', compose)
        self.assertIn('id="composeCustomerOrderResult"', html)
        self.assertIn('id="composeCustomerEmailGroup"', html)
        self.assertIn('id="composeCustomerEmailList"', html)
        ai_panel = html.split('id="composeAiPanelBody"', 1)[1]
        self.assertLess(ai_panel.find('id="composeCustomerEmailGroup"'), ai_panel.find('仅本封'))
        self.assertNotIn('id="composeCustomerEmailGroup"', html.split('id="composeTo"', 1)[1].split('id="composeCc"', 1)[0])
        self.assertIn('js/customer-email-extract.js', index)


if __name__ == '__main__':
    unittest.main()
