import os
import tempfile
import unittest
from unittest.mock import Mock, patch


if 'DATABASE_PATH' not in os.environ:
    _temp_dir = tempfile.mkdtemp(prefix='outlookEmail-order-lookup-')
    os.environ['DATABASE_PATH'] = os.path.join(_temp_dir, 'test.db')
if 'SECRET_KEY' not in os.environ:
    os.environ['SECRET_KEY'] = 'test-secret-key'

import web_outlook_app
from outlook_web.order_lookup import OrderLookupError, lookup_orders_by_email, summarize_order


class OrderLookupTests(unittest.TestCase):
    def test_summary_keeps_customer_service_fields_only(self):
        summary = summarize_order({
            'id': 9,
            'order_number': '1007',
            'created_at_bj': '2026-12-06 10:00:00',
            'financial_status': 'paid',
            'fulfillment_status': None,
            'total_price': '29.00',
            'currency': 'USD',
            'full_name': 'Linda Neesom',
            'tracking_number': 'JD0001',
            'email': 'buyer@example.com',
            'phone': '123',
            'address': 'secret street',
            'raw_data': {'token': 'nope'},
            'line_items': [
                {'title': 'Purple Cap', 'quantity': 1},
                {'name': 'Shirt', 'quantity': 2},
            ],
            'store': {'name': 'LunaBelley', 'domain': 'shop.example'},
        })

        self.assertEqual(summary['order_number'], '1007')
        self.assertEqual(summary['items'], ['Purple Cap', 'Shirt × 2'])
        self.assertEqual(summary['store_name'], 'LunaBelley')
        self.assertNotIn('phone', summary)
        self.assertNotIn('raw_data', summary)
        self.assertNotIn('address', summary)

    def test_lookup_sends_key_in_header_and_stops_on_redirect(self):
        response = Mock(status_code=200)
        response.json.return_value = {
            'success': True,
            'email': 'buyer@example.com',
            'orders': [{'id': 3, 'order_number': '1001', 'line_items': []}],
            'page': {'has_more': False, 'next_cursor': None},
        }
        with patch('outlook_web.order_lookup.requests.get', return_value=response) as get:
            result = lookup_orders_by_email(
                base_url='https://orders.example.test/',
                api_key='order-secret-key',
                email=' Buyer@Example.com ',
            )
        self.assertEqual(result['email'], 'buyer@example.com')
        self.assertEqual(result['orders'][0]['order_number'], '1001')
        self.assertFalse(result['page']['has_more'])
        self.assertEqual(
            get.call_args.args[0],
            'https://orders.example.test/api/open/v1/orders/by-email',
        )
        self.assertEqual(get.call_args.kwargs['headers']['X-Api-Key'], 'order-secret-key')
        self.assertNotIn('api_key', get.call_args.kwargs['params'])
        self.assertFalse(get.call_args.kwargs['allow_redirects'])

        redirected = Mock(status_code=302)
        redirected.json.side_effect = ValueError('not json')
        with patch('outlook_web.order_lookup.requests.get', return_value=redirected):
            with self.assertRaises(OrderLookupError) as caught:
                lookup_orders_by_email(
                    base_url='https://orders.example.test',
                    api_key='order-secret-key',
                    email='buyer@example.com',
                )
        self.assertIn('跳转', str(caught.exception))


class OrderLookupRouteTests(unittest.TestCase):
    def setUp(self):
        self.app = web_outlook_app.app
        self.app.config['TESTING'] = True
        self.app.config['WTF_CSRF_ENABLED'] = False
        self.client = self.app.test_client()
        with self.client.session_transaction() as sess:
            sess['logged_in'] = True
        with self.app.app_context():
            web_outlook_app.init_db()

    def test_route_requires_configuration_and_hides_the_key(self):
        missing = self.client.get('/api/ai/orders', query_string={'email': 'buyer@example.com'})
        self.assertEqual(missing.status_code, 400)
        self.assertIn('订单接口', missing.json['error'])

        self.client.put('/api/ai/settings', json={
            'order_api_base_url': 'https://orders.example.test',
            'order_api_key': 'order-secret-key',
        })
        payload = {
            'success': True,
            'email': 'buyer@example.com',
            'orders': [{'id': 3, 'order_number': '1001'}],
            'page': {'has_more': True, 'next_cursor': 'next-1'},
        }
        with patch('web_outlook_app.lookup_orders_by_email', return_value=payload) as lookup:
            response = self.client.get('/api/ai/orders', query_string={'email': 'buyer@example.com'})
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json['orders'][0]['order_number'], '1001')
        self.assertNotIn(b'order-secret-key', response.data)
        self.assertEqual(lookup.call_args.kwargs['api_key'], 'order-secret-key')
        self.assertEqual(lookup.call_args.kwargs['email'], 'buyer@example.com')


if __name__ == '__main__':
    unittest.main()
