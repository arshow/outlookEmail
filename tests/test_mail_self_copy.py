import importlib
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault('SECRET_KEY', 'test-secret-key')
os.environ['DATABASE_PATH'] = os.path.join(tempfile.mkdtemp(prefix='self-copy-'), 'test.db')

from outlook_web.mail_self_copy import (
    annotate_self_copy_items,
    graph_internet_message_headers,
    includes_own_address,
    message_is_self_copy,
    retained_self_copy_value,
    self_copy_fields_from_raw,
)

web_outlook_app = importlib.import_module('web_outlook_app')
ROOT = Path(__file__).resolve().parents[1]


class SelfCopyDetectionTests(unittest.TestCase):
    def test_header_and_recipient_rules(self):
        account = 'me@example.com'
        self.assertTrue(includes_own_address(account, ['buyer@example.com'], [account], []))
        self.assertFalse(includes_own_address(account, ['buyer@example.com'], [], []))
        self.assertEqual(
            graph_internet_message_headers(account, ['buyer@example.com'], [account], []),
            [{'name': 'x-self-copy', 'value': '1'}],
        )
        self.assertEqual(graph_internet_message_headers(account, ['buyer@example.com'], [], []), [])

        self.assertTrue(message_is_self_copy(account, {
            'from': 'Me <me@example.com>',
            'to': 'buyer@example.com',
            'cc': 'me@example.com',
        }))
        self.assertTrue(message_is_self_copy(account, {
            'from': 'me@example.com',
            'to': 'buyer@example.com',
            'self_copy_header': '1',
        }))
        self.assertFalse(message_is_self_copy(account, {
            'from': 'buyer@example.com',
            'to': account,
            'self_copy_header': '1',
        }))
        self.assertFalse(message_is_self_copy(account, {
            'from': account,
            'to': 'buyer@example.com',
        }))
        self.assertEqual(retained_self_copy_value(account, {
            'from': account,
            'cc': account,
        }, 'sent'), 0)

    def test_raw_header_round_trip(self):
        raw = (
            'From: me@example.com\r\n'
            'To: buyer@example.com\r\n'
            'Cc: me@example.com\r\n'
            'x-self-copy: 1\r\n'
            '\r\n'
            'thanks\r\n'
        )
        fields = self_copy_fields_from_raw(raw)
        self.assertTrue(message_is_self_copy('me@example.com', fields))

    def test_annotate_only_receipt_folders(self):
        items = [
            {'id': '1', 'folder': 'inbox', 'from': 'me@example.com', 'cc': 'me@example.com', 'is_read': False},
            {'id': '2', 'folder': 'sent', 'from': 'me@example.com', 'cc': 'me@example.com', 'is_read': False},
        ]
        annotate_self_copy_items('me@example.com', items)
        self.assertTrue(items[0]['is_self_copy'])
        self.assertFalse(items[1]['is_self_copy'])

    def test_mime_stamps_header_only_when_sender_is_a_recipient(self):
        stamped = web_outlook_app.build_graph_mime_bytes(
            from_email='me@example.com',
            to_list=['buyer@example.com'],
            cc_list=['me@example.com'],
            bcc_list=[],
            subject='Re: hi',
            body_html='<p>thanks</p>',
            body_text='thanks',
        )
        plain = web_outlook_app.build_graph_mime_bytes(
            from_email='me@example.com',
            to_list=['buyer@example.com'],
            cc_list=[],
            bcc_list=[],
            subject='Re: hi',
            body_html='<p>thanks</p>',
            body_text='thanks',
        )
        self.assertIn(b'x-self-copy: 1', stamped.lower())
        self.assertNotIn(b'x-self-copy:', plain.lower())

    def test_list_badge_is_wired(self):
        script = (ROOT / 'static' / 'js' / 'index' / '05-emails.js').read_text(encoding='utf-8')
        style = (ROOT / 'static' / 'css' / 'index' / '05-email-content.css').read_text(encoding='utf-8')
        self.assertIn('function renderSelfCopyBadge', script)
        self.assertIn('自发副本', script)
        self.assertIn('.email-self-copy-badge', style)


class SelfCopyForwardTests(unittest.TestCase):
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
            db.execute('DELETE FROM forwarding_events')
            db.execute("DELETE FROM settings WHERE key LIKE 'source_forwarding%'")
            db.execute('DELETE FROM retained_normal_mail_messages')
            db.execute('DELETE FROM accounts')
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
            account = web_outlook_app.get_account_by_email('rule@example.com')
            channel_id = db.execute(
                "SELECT id FROM notification_channels WHERE legacy_key='smtp'"
            ).fetchone()['id']
            web_outlook_app.forwarding_store.save_policy(db, {
                'scope_type': 'account',
                'scope_id': account['id'],
                'mode': 'custom',
                'channel_ids': [channel_id],
            })
            db.commit()
            self.account = account

    def test_list_upsert_records_self_copy_and_keeps_it(self):
        with self.app.app_context():
            web_outlook_app.upsert_retained_normal_mail_list_items(self.account, 'inbox', [{
                'id': 'self-row',
                'id_mode': 'graph',
                'folder': 'inbox',
                'from': 'rule@example.com',
                'to': 'buyer@example.com',
                'cc': 'rule@example.com',
                'subject': 'Re: hi',
                'date': '2099-06-01T00:00:00Z',
                'is_read': False,
            }])
            db = web_outlook_app.get_db()
            row = db.execute(
                '''
                SELECT is_self_copy, cc FROM retained_normal_mail_messages
                WHERE provider_message_id = 'self-row'
                '''
            ).fetchone()
            self.assertEqual(row['is_self_copy'], 1)
            self.assertIn('rule@example.com', row['cc'])
            web_outlook_app.upsert_retained_normal_mail_list_items(self.account, 'inbox', [{
                'id': 'self-row',
                'id_mode': 'graph',
                'folder': 'inbox',
                'from': 'rule@example.com',
                'to': 'buyer@example.com',
                'subject': 'Re: hi',
                'date': '2099-06-01T00:00:00Z',
                'is_read': True,
            }])
            kept = db.execute(
                '''
                SELECT is_self_copy FROM retained_normal_mail_messages
                WHERE provider_message_id = 'self-row'
                '''
            ).fetchone()
            self.assertEqual(kept['is_self_copy'], 1)

    def test_forward_skips_self_copy_and_still_sends_other_mail(self):
        enqueued = []

        def capture_enqueue(conn, route, message_id, received_at, payload, source_name='', group_id=None):
            enqueued.append(message_id)
            return 11

        def detail(_account, message_id, folder='inbox'):
            if message_id == 'self-1':
                return {
                    'id': 'self-1',
                    'from': 'Me <rule@example.com>',
                    'to': 'buyer@example.com',
                    'cc': 'rule@example.com',
                    'subject': 'Re: hi',
                    'body': 'thanks',
                    'body_type': 'text',
                    'date': '2099-06-01T00:00:00Z',
                }
            return {
                'id': 'real-1',
                'from': 'buyer@example.com',
                'to': 'rule@example.com',
                'self_copy_header': '1',
                'subject': 'Question',
                'body': 'hello',
                'body_type': 'text',
                'date': '2099-06-01T00:05:00Z',
            }

        candidates = {
            'success': True,
            'emails': [
                {
                    'id': 'self-1',
                    'date': '2099-06-01T00:00:00Z',
                    'folder': 'inbox',
                    'is_read': False,
                    'id_mode': 'uid',
                },
                {
                    'id': 'real-1',
                    'date': '2099-06-01T00:05:00Z',
                    'folder': 'inbox',
                    'is_read': False,
                    'id_mode': 'uid',
                },
            ],
        }
        with self.app.app_context(), \
                patch.object(web_outlook_app, 'fetch_forward_candidates', return_value=candidates), \
                patch.object(web_outlook_app, 'fetch_forward_detail', side_effect=detail), \
                patch.object(web_outlook_app, 'enqueue_forwarding_event', side_effect=capture_enqueue), \
                patch.object(web_outlook_app, 'process_forwarding_event', return_value=(True, False)), \
                patch.object(web_outlook_app, 'mark_unread_self_copies_read') as mark_read:
            result = web_outlook_app.process_forwarding_account(self.account, {
                'source_routing': True,
                'include_junkemail': False,
                'forward_window_start': None,
            })

        self.assertEqual(enqueued, ['real-1'])
        self.assertEqual(result['pending_count'], 2)
        mark_read.assert_called_once()
        marked = mark_read.call_args.args[1][0]
        self.assertEqual(marked['id'], 'self-1')
        self.assertTrue(marked['is_self_copy'])


if __name__ == '__main__':
    unittest.main()
