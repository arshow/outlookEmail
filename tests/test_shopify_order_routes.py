import importlib
import os
import sys
import unittest
from pathlib import Path
from unittest.mock import patch


os.environ.setdefault('SECRET_KEY', 'test-secret-key')
ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

web_outlook_app = importlib.import_module('web_outlook_app')


class ShopifyOrderRouteTests(unittest.TestCase):
    def setUp(self):
        self.app = web_outlook_app.app
        self.app.config['TESTING'] = True
        self.app.config['WTF_CSRF_ENABLED'] = False
        self.client = self.app.test_client()
        with self.client.session_transaction() as session:
            session['logged_in'] = True

    def test_graph_list_item_gets_dynamic_shopify_order_flag(self):
        raw_item = {
            'id': 'graph-1',
            'subject': '[Demo] Order DE#1001 placed by A Buyer',
            'from': {'emailAddress': {'address': 'store+12345@t.shopifyemail.com'}},
            'bodyPreview': 'New order created',
        }
        item = web_outlook_app.format_graph_email_item(raw_item, 'inbox')

        self.assertTrue(item['is_shopify_order'])

    def test_retained_list_item_gets_dynamic_shopify_order_flag(self):
        row = {
            'provider_message_id': 'retained-1',
            'subject': '[Demo] Order DE#1001 placed by A Buyer',
            'sender': 'store+12345@t.shopifyemail.com',
            'recipients': '',
            'cc': '',
            'received_at': '',
            'is_read': 0,
            'is_flagged': 0,
            'is_self_copy': 0,
            'has_attachments': 0,
            'body_preview': 'New order created',
            'folder': 'inbox',
            'id_mode': 'graph',
        }
        item = web_outlook_app.retained_mail_row_to_list_item(row)

        self.assertTrue(item['is_shopify_order'])

    def test_detail_endpoint_gets_dynamic_shopify_order_flag(self):
        account = {'email': 'shopify@example.com', 'account_type': 'outlook'}
        detail = {
            'id': 'detail-1',
            'subject': '[Demo] Order DE#1001 placed by A Buyer',
            'from': 'store+12345@t.shopifyemail.com',
            'body': '<p>New order created</p>',
            'body_type': 'html',
        }
        with patch.object(web_outlook_app, 'get_account_by_email', return_value=account), \
                patch.object(web_outlook_app, 'fetch_email_detail_for_account', return_value={
                    'success': True,
                    'email': detail,
                }), \
                patch.object(web_outlook_app, 'prepare_email_detail_inline_images', return_value=detail), \
                patch.object(web_outlook_app, 'attach_email_notes_to_result'), \
                patch.object(web_outlook_app, 'annotate_self_copy_items'):
            response = self.client.get('/api/email/shopify@example.com/detail-1')

        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.get_json()['email']['is_shopify_order'])


if __name__ == '__main__':
    unittest.main()
