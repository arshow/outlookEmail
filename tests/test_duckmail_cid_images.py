import base64
import os
import tempfile
import unittest
from unittest.mock import patch


if 'DATABASE_PATH' not in os.environ:
    _temp_dir = tempfile.mkdtemp(prefix='outlookEmail-duckmail-cid-')
    os.environ['DATABASE_PATH'] = os.path.join(_temp_dir, 'test.db')
if 'SECRET_KEY' not in os.environ:
    os.environ['SECRET_KEY'] = 'test-secret-key'

import web_outlook_app


class DuckMailCidImageTests(unittest.TestCase):
    email_addr = 'reader@duckmail.example.test'
    account_id = 'duckmail-account-1'
    message_id = 'duckmail-message-1'

    def setUp(self):
        self.app = web_outlook_app.app
        self.app.config['TESTING'] = True
        self.app.config['WTF_CSRF_ENABLED'] = False
        self.client = self.app.test_client()
        with self.client.session_transaction() as session:
            session['logged_in'] = True
            session['login_session_version'] = web_outlook_app.DEFAULT_LOGIN_SESSION_VERSION

        with self.app.app_context():
            web_outlook_app.init_db()
            db = web_outlook_app.get_db()
            db.execute('DELETE FROM temp_email_messages')
            db.execute('DELETE FROM temp_emails')
            db.commit()
            self.assertTrue(web_outlook_app.add_temp_email(
                self.email_addr,
                provider='duckmail',
                duckmail_token='test-token',
                duckmail_account_id=self.account_id,
            ))

    def raw_email(self, body):
        png = base64.b64decode(
            'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/WtcAAAAASUVORK5CYII='
        )
        return '\r\n'.join([
            'From: sender@example.test',
            f'To: {self.email_addr}',
            'Subject: Inline image',
            'Date: Fri, 04 Dec 2026 08:00:00 +0000',
            'MIME-Version: 1.0',
            'Content-Type: multipart/related; boundary="duckmail-cid-boundary"',
            '',
            '--duckmail-cid-boundary',
            'Content-Type: text/html; charset="utf-8"',
            'Content-Transfer-Encoding: 7bit',
            '',
            body,
            '--duckmail-cid-boundary',
            'Content-Type: image/png; name="inline.png"',
            'Content-Transfer-Encoding: base64',
            'Content-ID: <logo@example.test>',
            'Content-Disposition: inline; filename="inline.png"',
            '',
            base64.b64encode(png).decode('ascii'),
            '--duckmail-cid-boundary--',
            '',
        ])

    def account_info(self, address=None):
        return {
            'id': self.account_id,
            'address': address or self.email_addr,
        }

    def detail(self, html):
        return {
            'id': self.message_id,
            'accountId': self.account_id,
            'from': {'address': 'sender@example.test'},
            'subject': 'Inline image',
            'html': [html],
            'text': '',
            'createdAt': '2026-12-04T08:00:00Z',
        }

    def get_response(self):
        return self.client.get(
            f'/api/temp-emails/{self.email_addr}/messages/{self.message_id}'
        )

    def test_detail_fetches_trusted_json_source_and_caches_inlined_html(self):
        body = '<img src="cid:logo@example.test">'
        raw_source = self.raw_email(body)
        calls = []

        def request(method, endpoint, token=None, json_data=None, params=None):
            calls.append((method, endpoint, token))
            if endpoint == '/me':
                return self.account_info()
            if endpoint == f'/sources/{self.message_id}':
                return {
                    'id': self.message_id,
                    'data': raw_source,
                    'downloadUrl': 'https://untrusted.example/source',
                }
            self.fail(f'unexpected DuckMail endpoint: {endpoint}')

        with patch.object(web_outlook_app, 'get_duckmail_token_for_email', return_value='test-token'), \
                patch.object(web_outlook_app, 'duckmail_get_message_detail', return_value=self.detail(body)), \
                patch.object(web_outlook_app, 'duckmail_request', side_effect=request), \
                patch.object(web_outlook_app.requests, 'get') as external_get:
            response = self.get_response()
            self.assertEqual(response.status_code, 200)
            self.assertIn('src="data:image/png;base64,', response.get_json()['email']['body'])
            self.assertNotIn('cid:', response.get_json()['email']['body'])

            cached_response = self.get_response()
            self.assertEqual(cached_response.status_code, 200)
            self.assertNotIn('cid:', cached_response.get_json()['email']['body'])

        self.assertEqual([endpoint for _, endpoint, _ in calls], ['/me', f'/sources/{self.message_id}'])
        self.assertTrue(all(token == 'test-token' for _, _, token in calls))
        external_get.assert_not_called()
        with self.app.app_context():
            cached = web_outlook_app.get_temp_email_message_by_id_for_address(
                self.message_id, self.email_addr
            )
        self.assertIn('data:image/png;base64,', cached['html_content'])

    def test_old_cache_is_backfilled_and_keeps_successful_image_when_another_cid_is_missing(self):
        body = '<img src="cid:logo@example.test"><img src="cid:missing@example.test">'
        raw_source = self.raw_email(body)
        with self.app.app_context():
            web_outlook_app.save_temp_email_messages(self.email_addr, [{
                'id': self.message_id,
                'from_address': 'sender@example.test',
                'subject': 'Inline image',
                'content': '',
                'html_content': body,
                'has_html': True,
                'timestamp': 1796371200,
            }])

        calls = []

        def request(method, endpoint, token=None, json_data=None, params=None):
            calls.append(endpoint)
            if endpoint == '/me':
                return self.account_info()
            if endpoint == f'/sources/{self.message_id}':
                return {'id': self.message_id, 'data': raw_source}
            self.fail(f'unexpected DuckMail endpoint: {endpoint}')

        with patch.object(web_outlook_app, 'get_duckmail_token_for_email', return_value='test-token'), \
                patch.object(web_outlook_app, 'duckmail_get_message_detail') as get_detail, \
                patch.object(web_outlook_app, 'duckmail_request', side_effect=request):
            response = self.get_response()

        self.assertEqual(response.status_code, 200)
        body_after = response.get_json()['email']['body']
        self.assertIn('src="data:image/png;base64,', body_after)
        self.assertIn('src="cid:missing@example.test"', body_after)
        self.assertEqual(calls, ['/me', f'/sources/{self.message_id}'])
        get_detail.assert_not_called()
        with self.app.app_context():
            cached = web_outlook_app.get_temp_email_message_by_id_for_address(
                self.message_id, self.email_addr
            )
        self.assertEqual(cached['html_content'], body_after)

    def test_external_url_with_cid_query_does_not_fetch_source(self):
        body = '<img src="https://tracker.example/pixel?next=cid:logo@example.test">'
        with patch.object(web_outlook_app, 'get_duckmail_token_for_email', return_value='test-token'), \
                patch.object(web_outlook_app, 'duckmail_get_message_detail', return_value=self.detail(body)), \
                patch.object(web_outlook_app, 'duckmail_request') as request:
            response = self.get_response()

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.get_json()['email']['body'], body)
        request.assert_not_called()

    def test_account_mismatch_keeps_original_body_without_requesting_source(self):
        body = '<img src="cid:logo@example.test">'
        with self.app.app_context():
            web_outlook_app.save_temp_email_messages(self.email_addr, [{
                'id': self.message_id,
                'from_address': 'sender@example.test',
                'subject': 'Inline image',
                'html_content': body,
                'has_html': True,
            }])

        calls = []

        def request(method, endpoint, token=None, json_data=None, params=None):
            calls.append(endpoint)
            return self.account_info('other@duckmail.example.test')

        with patch.object(web_outlook_app, 'get_duckmail_token_for_email', return_value='test-token'), \
                patch.object(web_outlook_app, 'duckmail_request', side_effect=request):
            response = self.get_response()

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.get_json()['email']['body'], body)
        self.assertEqual(calls, ['/me'])


if __name__ == '__main__':
    unittest.main()
