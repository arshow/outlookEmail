import importlib
import io
import os
import sys
import tempfile
import unittest
from unittest.mock import MagicMock, patch


os.environ.setdefault('SECRET_KEY', 'test-secret-key')
if 'DATABASE_PATH' not in os.environ:
    _temp_dir = tempfile.mkdtemp(prefix='outlookEmail-send-tests-')
    os.environ['DATABASE_PATH'] = os.path.join(_temp_dir, 'test.db')
ROOT_DIR = os.path.dirname(os.path.dirname(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

web_outlook_app = importlib.import_module('web_outlook_app')


class EmailSendApiTests(unittest.TestCase):
    def setUp(self):
        self.app = web_outlook_app.app
        self.app.config['TESTING'] = True
        self.app.config['WTF_CSRF_ENABLED'] = False
        self.client = self.app.test_client()
        with self.client.session_transaction() as session:
            session['logged_in'] = True

        with self.app.app_context():
            web_outlook_app.init_db()
            db = web_outlook_app.get_db()
            db.execute('DELETE FROM accounts')
            db.execute("DELETE FROM groups WHERE name NOT IN ('默认分组', '临时邮箱')")
            db.commit()
            self.assertTrue(web_outlook_app.add_account(
                'sender@outlook.com',
                'password',
                'client-id',
                'refresh-token',
                group_id=1,
                account_type='outlook',
                provider='outlook',
            ))
            self.assertTrue(web_outlook_app.add_account(
                'imap-user@qq.com',
                '',
                '',
                '',
                group_id=1,
                account_type='imap',
                provider='qq',
                imap_password='auth-code',
            ))
            self.assertTrue(web_outlook_app.add_account(
                'custom@example.com',
                '',
                '',
                '',
                group_id=1,
                account_type='imap',
                provider='custom',
                imap_host='imap.example.com',
                imap_password='auth-code',
                smtp_host='',
            ))

    def test_oauth_scopes_include_mail_send(self):
        self.assertIn(
            'https://graph.microsoft.com/Mail.Send',
            web_outlook_app.OAUTH_GRAPH_SCOPES,
        )
        self.assertIn(
            'https://graph.microsoft.com/Mail.Send',
            web_outlook_app.OAUTH_SCOPES,
        )

    def test_send_requires_recipients(self):
        response = self.client.post('/api/emails/send', json={
            'email': 'sender@outlook.com',
            'subject': 'hi',
            'body_html': '<p>hello</p>',
        })
        self.assertEqual(response.status_code, 400)
        self.assertFalse(response.get_json()['success'])

    def test_send_via_graph_success(self):
        with patch.object(web_outlook_app, 'send_email_via_graph', return_value={'success': True}) as mocked:
            response = self.client.post('/api/emails/send', json={
                'email': 'sender@outlook.com',
                'to': ['a@example.com'],
                'subject': 'hello',
                'body_html': '<p>world</p>',
            })
        self.assertEqual(response.status_code, 200)
        payload = response.get_json()
        self.assertTrue(payload['success'])
        mocked.assert_called_once()

    def test_send_graph_missing_scope(self):
        error = web_outlook_app.build_error_payload(
            'GRAPH_MAIL_SEND_SCOPE_REQUIRED',
            '当前账号缺少 Mail.Send 权限，请重新授权后再发信',
            'GraphAPIError',
            403,
        )
        with patch.object(web_outlook_app, 'send_email_via_graph', return_value={'success': False, 'error': error}):
            response = self.client.post('/api/emails/send', json={
                'email': 'sender@outlook.com',
                'to': ['a@example.com'],
                'subject': 'hello',
                'body_text': 'world',
            })
        self.assertEqual(response.status_code, 403)
        payload = response.get_json()
        self.assertFalse(payload['success'])
        self.assertEqual(payload['code'], 'GRAPH_MAIL_SEND_SCOPE_REQUIRED')

    def test_reply_via_graph(self):
        with patch.object(web_outlook_app, 'reply_email_via_graph', return_value={'success': True, 'message_id': 'draft-1'}) as mocked:
            response = self.client.post('/api/emails/reply', json={
                'email': 'sender@outlook.com',
                'message_id': 'AAMk-1',
                'body_html': '<p>thanks</p>',
                'reply_all': False,
            })
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.get_json()['success'])
        mocked.assert_called_once()

    def test_imap_smtp_send_success(self):
        with patch.object(web_outlook_app, 'send_email_via_account_smtp', return_value={'success': True}) as mocked:
            response = self.client.post('/api/emails/send', json={
                'email': 'imap-user@qq.com',
                'to': ['a@example.com'],
                'subject': 'smtp',
                'body_text': 'hello',
            })
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.get_json()['success'])
        mocked.assert_called_once()

    def test_custom_imap_smtp_survives_edit_and_is_used_for_send(self):
        email = 'custom@example.com'
        with self.app.app_context():
            account_id = web_outlook_app.get_account_by_email(email)['id']
        url = f'/api/accounts/{account_id}'
        edit = dict(email=email, account_type='imap', provider='custom', imap_host='imap.example.com')
        smtp = dict(smtp_host='smtp.example.com', smtp_port=465, smtp_use_ssl=True, smtp_use_tls=False)
        self.assertTrue(self.client.put(url, json={**edit, **smtp}).get_json()['success'])
        saved = self.client.get(url).get_json()['account']
        self.assertEqual({key: saved[key] for key in smtp}, smtp)

        self.assertTrue(self.client.put(url, json={**edit, 'remark': 'updated'}).get_json()['success'])
        with patch.object(web_outlook_app, 'send_smtp_message', return_value={'success': True}) as send:
            result = self.client.post('/api/emails/send', json={
                'email': email, 'to': ['a@example.com'], 'subject': 'test', 'body_text': 'hello',
            })
        self.assertTrue(result.get_json()['success'])
        config = send.call_args.args[0]
        self.assertEqual(config['host'], smtp['smtp_host'])
        self.assertEqual(config['port'], 465)
        self.assertTrue(config['use_ssl'])
        self.assertFalse(config['use_tls'])

    def test_custom_imap_without_smtp_rejected(self):
        with patch.object(
            web_outlook_app,
            'send_email_via_account_smtp',
            return_value={
                'success': False,
                'error': web_outlook_app.build_error_payload(
                    'SMTP_CONFIG_REQUIRED',
                    '当前账号未配置 SMTP，无法发信',
                    'ValidationError',
                    400,
                ),
            },
        ):
            response = self.client.post('/api/emails/send', json={
                'email': 'custom@example.com',
                'to': ['a@example.com'],
                'subject': 'smtp',
                'body_text': 'hello',
            })
        self.assertEqual(response.status_code, 400)
        payload = response.get_json()
        self.assertFalse(payload['success'])
        self.assertEqual(payload['code'], 'SMTP_CONFIG_REQUIRED')

    def test_attachment_blocked_extension(self):
        data = {
            'email': 'sender@outlook.com',
            'to': '["a@example.com"]',
            'subject': 'with attach',
            'body_html': '<p>x</p>',
        }
        data_files = {
            'attachments': (io.BytesIO(b'malware'), 'evil.exe'),
        }
        with patch.object(web_outlook_app, 'send_email_via_graph', return_value={'success': True}) as mocked:
            response = self.client.post(
                '/api/emails/send',
                data={**data, **{'attachments': data_files['attachments']}},
                content_type='multipart/form-data',
            )
        self.assertEqual(response.status_code, 400)
        payload = response.get_json()
        self.assertFalse(payload['success'])
        self.assertEqual(payload['code'], 'EMAIL_ATTACHMENT_BLOCKED')
        mocked.assert_not_called()

    def test_attachment_too_large(self):
        big = b'x' * (web_outlook_app.EMAIL_ATTACHMENT_MAX_BYTES + 1)
        with patch.object(web_outlook_app, 'send_email_via_graph', return_value={'success': True}) as mocked:
            response = self.client.post(
                '/api/emails/send',
                data={
                    'email': 'sender@outlook.com',
                    'to': '["a@example.com"]',
                    'subject': 'big',
                    'body_text': 'x',
                    'attachments': (io.BytesIO(big), 'big.bin'),
                },
                content_type='multipart/form-data',
            )
        self.assertEqual(response.status_code, 400)
        payload = response.get_json()
        self.assertEqual(payload['code'], 'EMAIL_ATTACHMENT_TOO_LARGE')
        mocked.assert_not_called()

    def test_resolve_qq_smtp_preset(self):
        with self.app.app_context():
            account = web_outlook_app.get_account_by_email('imap-user@qq.com')
            config = web_outlook_app.resolve_account_smtp_config(account)
        self.assertEqual(config['host'], 'smtp.qq.com')
        self.assertEqual(config['port'], 465)
        self.assertTrue(config['use_ssl'])

    def test_normalize_compose_message_id_strips_selection_key(self):
        self.assertEqual(
            web_outlook_app.normalize_compose_message_id('12::inbox::graph::AAMkAGI2'),
            'AAMkAGI2',
        )
        self.assertEqual(
            web_outlook_app.normalize_compose_message_id('inbox::graph::AAMkAGI2'),
            'AAMkAGI2',
        )
        self.assertEqual(
            web_outlook_app.normalize_compose_message_id('AAMkAGI2'),
            'AAMkAGI2',
        )

    def test_build_graph_message_action_url_encodes_id(self):
        url = web_outlook_app.build_graph_message_action_url('inbox::graph::AAMk/A+B=', 'createReply')
        self.assertTrue(url.endswith('/createReply'))
        self.assertIn('/me/messages/', url)
        self.assertNotIn('AAMk/A+B=', url)
        self.assertIn('AAMk%2FA%2BB%3D', url)

    def test_reply_normalizes_selection_key_message_id(self):
        with patch.object(
            web_outlook_app,
            'reply_email_via_graph',
            return_value={'success': True, 'message_id': 'draft-1'},
        ) as mocked:
            response = self.client.post('/api/emails/reply', json={
                'email': 'sender@outlook.com',
                'message_id': 'sender@outlook.com::inbox::graph::AAMkRealId',
                'body_html': '<p>hi</p>',
                'reply_all': False,
            })
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.get_json()['success'])
        self.assertEqual(mocked.call_args.kwargs['message_id'], 'AAMkRealId')

    def test_sequence_id_is_not_a_graph_message_id(self):
        self.assertFalse(web_outlook_app.is_graph_provider_message_id('56'))
        self.assertTrue(web_outlook_app.is_graph_provider_message_id(
            'AQMkADAwATMwMAExLWI2NjMtMTgyYy0wMAItMDAKAAAA=='
        ))

    def test_choose_graph_relink_candidate_matches_sender_and_time(self):
        chosen = web_outlook_app.choose_graph_relink_candidate(
            [
                {
                    'id': 'AQMkLIVE=',
                    'receivedDateTime': '2026-10-24T10:35:50Z',
                    'from': {'emailAddress': {'address': 'brendan@gmail.com'}},
                },
                {
                    'id': 'AQMkOLDER=',
                    'receivedDateTime': '2026-10-20T10:35:50Z',
                    'from': {'emailAddress': {'address': 'brendan@gmail.com'}},
                },
            ],
            sender='Brenda Nisbet <brendan@gmail.com>',
            received_at='2026-10-24T10:35:50Z',
            exclude_id='AQMkSTALE=',
        )
        self.assertEqual(chosen, 'AQMkLIVE=')

    def test_relink_finds_live_graph_id_from_retained_metadata(self):
        with self.app.app_context():
            account = web_outlook_app.get_account_by_email('sender@outlook.com')
            db = web_outlook_app.get_db()
            db.execute(
                '''
                INSERT INTO retained_normal_mail_messages (
                    account_id, folder, provider_message_id, id_mode,
                    subject, sender, received_at
                ) VALUES (?, 'junkemail', 'AQMkSTALE=', 'graph', ?, ?, ?)
                ''',
                (
                    account['id'],
                    'Re: Order AM#1004 confirmed',
                    'Brenda Nisbet <brendan@gmail.com>',
                    '2026-10-24T10:35:50Z',
                ),
            )
            db.commit()
            response = MagicMock()
            response.status_code = 200
            response.content = b'{"value":[]}'
            response.json.return_value = {
                'value': [{
                    'id': 'AQMkLIVE=',
                    'receivedDateTime': '2026-10-24T10:35:50Z',
                    'from': {'emailAddress': {'address': 'brendan@gmail.com'}},
                }],
            }
            with patch.object(web_outlook_app, 'get_with_proxy_fallback', return_value=response) as requested:
                found = web_outlook_app.relink_graph_compose_message_id(
                    account,
                    'token',
                    'AQMkSTALE=',
                )
        self.assertEqual(found, 'AQMkLIVE=')
        self.assertIn("subject eq 'Re: Order AM#1004 confirmed'", requested.call_args.kwargs['params']['$filter'])

    def test_create_reply_retries_with_relinked_id_after_item_not_found(self):
        calls = []

        def create(_token, **kwargs):
            calls.append(kwargs['message_id'])
            if kwargs['message_id'] == 'AQMkSTALE=':
                return {
                    'success': False,
                    'error': {
                        'code': 'GRAPH_CREATE_DRAFT_FAILED',
                        'details': '{"error": {"code": "ErrorItemNotFound"}}',
                    },
                }
            return {'success': True, 'message_id': 'draft-1'}

        with self.app.app_context(), patch.object(
            web_outlook_app, '_graph_create_and_send', side_effect=create
        ), patch.object(
            web_outlook_app, 'relink_graph_compose_message_id', return_value='AQMkLIVE='
        ):
            result, used_id = web_outlook_app._create_graph_draft_with_relink(
                {'id': 1},
                'token',
                message_id='AQMkSTALE=',
                action='createReply',
                body_html='<p>hi</p>',
                body_text='',
                to_list=['a@example.com'],
                cc_list=None,
                bcc_list=None,
                subject=None,
                attachments=[],
            )
        self.assertTrue(result['success'])
        self.assertEqual(calls, ['AQMkSTALE=', 'AQMkLIVE='])
        self.assertEqual(used_id, 'AQMkLIVE=')

    def test_create_reply_relinks_imap_sequence_before_calling_graph(self):
        with self.app.app_context(), patch.object(
            web_outlook_app, 'relink_graph_compose_message_id', return_value='AQMkLIVE='
        ) as relink, patch.object(
            web_outlook_app, '_graph_create_and_send', return_value={'success': True, 'message_id': 'draft-1'}
        ) as create:
            result, used_id = web_outlook_app._create_graph_draft_with_relink(
                {'id': 1},
                'token',
                message_id='56',
                action='createReply',
                body_html='<p>hi</p>',
                body_text='',
                to_list=['a@example.com'],
                cc_list=None,
                bcc_list=None,
                subject=None,
                attachments=[],
            )
        self.assertTrue(result['success'])
        self.assertEqual(used_id, 'AQMkLIVE=')
        relink.assert_called_once()
        self.assertEqual(create.call_args.kwargs['message_id'], 'AQMkLIVE=')


class GraphMimeSendTests(unittest.TestCase):
    def test_mime_bytes_are_multipart_not_tnef(self):
        raw = web_outlook_app.build_graph_mime_bytes(
            from_email='marmaxogbor@hotmail.com',
            to_list=['angelomarano1960@gmail.com'],
            cc_list=['marmaxogbor@hotmail.com'],
            bcc_list=[],
            subject='RE: Order #1001 confirmed',
            body_html='<p>On the way</p>',
            body_text='On the way',
            attachments=[],
            in_reply_to='<parent@mail.gmail.com>',
            references='<parent@mail.gmail.com>',
        )
        lowered = raw.lower()
        self.assertIn(b'multipart/alternative', lowered)
        self.assertIn(b'text/html', lowered)
        self.assertIn(b'text/plain', lowered)
        self.assertNotIn(b'application/ms-tnef', lowered)
        self.assertNotIn(b'winmail.dat', lowered)
        self.assertIn(b'in-reply-to:', lowered)
        self.assertIn(b'<parent@mail.gmail.com>', raw)

    def test_create_reply_sends_mime_draft(self):
        parent = MagicMock(status_code=200, content=b'{}')
        parent.json.return_value = {
            'internetMessageId': '<parent@mail.gmail.com>',
            'subject': 'Order #1001 confirmed',
        }
        created = MagicMock(status_code=201, content=b'{"id":"draft-9"}')
        created.json.return_value = {'id': 'draft-9'}
        sent = MagicMock(status_code=202, content=b'')
        with patch.object(web_outlook_app, 'get_with_proxy_fallback', return_value=parent), \
             patch.object(web_outlook_app, 'graph_post_mime', return_value=created) as mime, \
             patch.object(web_outlook_app, 'graph_send_json', return_value=sent) as json_call:
            result = web_outlook_app._graph_create_and_send(
                'token',
                message_id='AAMkParent',
                action='createReply',
                body_html='<p>thanks</p>',
                body_text='thanks',
                to_list=['buyer@gmail.com'],
                cc_list=['me@hotmail.com'],
                bcc_list=[],
                subject='RE: Order #1001 confirmed',
                attachments=[],
                from_email='me@hotmail.com',
            )
        self.assertTrue(result['success'])
        self.assertEqual(result['message_id'], 'draft-9')
        mime.assert_called_once()
        self.assertTrue(mime.call_args.args[1].endswith('/createReply'))
        raw = mime.call_args.args[2]
        self.assertIn(b'multipart/alternative', raw.lower())
        self.assertNotIn(b'application/ms-tnef', raw.lower())
        self.assertIn(b'<parent@mail.gmail.com>', raw)
        self.assertEqual(json_call.call_count, 1)
        self.assertTrue(json_call.call_args.args[1].endswith('/draft-9/send') or json_call.call_args.args[1].endswith('/send'))

    def test_create_reply_mime_400_falls_back_to_json(self):
        parent = MagicMock(status_code=200, content=b'{}')
        parent.json.return_value = {
            'internetMessageId': '<parent@mail.gmail.com>',
            'subject': 'Hi',
        }
        rejected = MagicMock(status_code=400, content=b'{"error":{"code":"ErrorMimeContentInvalidBase64String"}}')
        rejected.json.return_value = {'error': {'code': 'ErrorMimeContentInvalidBase64String'}}
        created = MagicMock(status_code=201, content=b'{"id":"draft-json"}')
        created.json.return_value = {'id': 'draft-json'}
        patched = MagicMock(status_code=200, content=b'{}')
        patched.json.return_value = {'id': 'draft-json'}
        sent = MagicMock(status_code=202, content=b'')
        with patch.object(web_outlook_app, 'get_with_proxy_fallback', return_value=parent), \
             patch.object(web_outlook_app, 'graph_post_mime', return_value=rejected), \
             patch.object(web_outlook_app, 'graph_send_json', side_effect=[created, patched, sent]) as json_call:
            result = web_outlook_app._graph_create_and_send(
                'token',
                message_id='AAMkParent',
                action='createReply',
                body_html='<p>thanks</p>',
                body_text='',
                to_list=['buyer@gmail.com'],
                cc_list=None,
                bcc_list=None,
                subject='RE: Hi',
                attachments=[],
                from_email='me@hotmail.com',
            )
        self.assertTrue(result['success'])
        self.assertEqual(result['message_id'], 'draft-json')
        self.assertEqual(json_call.call_count, 3)

    def test_missing_message_does_not_fall_back_to_json(self):
        parent = MagicMock(status_code=404, content=b'{}')
        parent.json.return_value = {}
        missing = MagicMock(status_code=404, content=b'{"error":{"code":"ErrorItemNotFound"}}')
        missing.json.return_value = {'error': {'code': 'ErrorItemNotFound', 'message': 'not found'}}
        with patch.object(web_outlook_app, 'get_with_proxy_fallback', return_value=parent), \
             patch.object(web_outlook_app, 'graph_post_mime', return_value=missing), \
             patch.object(web_outlook_app, 'graph_send_json') as json_call:
            result = web_outlook_app._graph_create_and_send(
                'token',
                message_id='AAMkMissing',
                action='createReply',
                body_html='<p>thanks</p>',
                body_text='',
                to_list=['buyer@gmail.com'],
                cc_list=[],
                bcc_list=[],
                subject='RE: Hi',
                attachments=[],
                from_email='me@hotmail.com',
            )
        self.assertFalse(result['success'])
        self.assertEqual(result['error']['code'], 'GRAPH_CREATE_DRAFT_FAILED')
        json_call.assert_not_called()

    def test_send_mail_uses_mime(self):
        sent = MagicMock(status_code=202, content=b'')
        with patch.object(
            web_outlook_app,
            'get_access_token_graph_result',
            return_value={'success': True, 'access_token': 'tok'},
        ), patch.object(web_outlook_app, 'graph_post_mime', return_value=sent) as mime, \
           patch.object(web_outlook_app, 'graph_send_json') as json_call:
            result = web_outlook_app.send_email_via_graph(
                {'email': 'me@hotmail.com', 'client_id': 'c', 'refresh_token': 'r'},
                to_list=['a@example.com'],
                cc_list=[],
                bcc_list=[],
                subject='Hello',
                body_html='<p>Hi</p>',
                body_text='Hi',
                attachments=[],
            )
        self.assertTrue(result['success'])
        mime.assert_called_once()
        self.assertTrue(mime.call_args.args[1].endswith('/sendMail'))
        self.assertNotIn(b'application/ms-tnef', mime.call_args.args[2].lower())
        json_call.assert_not_called()


if __name__ == '__main__':
    unittest.main()
