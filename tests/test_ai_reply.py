import json
import os
import tempfile
import unittest
from unittest.mock import Mock, patch


if 'DATABASE_PATH' not in os.environ:
    _temp_dir = tempfile.mkdtemp(prefix='outlookEmail-ai-reply-')
    os.environ['DATABASE_PATH'] = os.path.join(_temp_dir, 'test.db')
if 'SECRET_KEY' not in os.environ:
    os.environ['SECRET_KEY'] = 'test-secret-key'

import web_outlook_app


class AiReplyTestCase(unittest.TestCase):
    def setUp(self):
        self.app = web_outlook_app.app
        self.app.config['TESTING'] = True
        self.app.config['WTF_CSRF_ENABLED'] = False
        self.client = self.app.test_client()

        with self.client.session_transaction() as sess:
            sess['logged_in'] = True

        with self.app.app_context():
            web_outlook_app.init_db()
            db = web_outlook_app.get_db()
            db.execute('DELETE FROM ai_drafts')
            db.execute('DELETE FROM ai_analysis_runs')
            db.execute('DELETE FROM ai_openai_usage')
            db.execute('DELETE FROM ai_model_usage')
            db.execute('DELETE FROM ai_model_prices')
            db.execute('DELETE FROM ai_knowledge_entries')
            db.execute('DELETE FROM ai_rule_versions')
            db.execute('DELETE FROM retained_normal_mail_messages')
            db.execute(
                "DELETE FROM accounts WHERE email IN (?, ?)",
                ('user@example.com', 'user2@example.com'),
            )
            db.execute('UPDATE ai_knowledge_meta SET revision = 1 WHERE id = 1')
            for key in (
                'ai_reply_enabled',
                'ai_reply_provider',
                'ai_reply_model',
                'ai_reply_gemini_api_key',
                'ai_reply_deepseek_api_key',
                'ai_reply_deepseek_generation',
                'ai_reply_openai_api_key',
                'ai_reply_openai_base_url',
                'ai_reply_openai_remark',
                'ai_reply_openai_generation',
                'ai_reply_gemini_remark',
                'ai_reply_deepseek_remark',
                'ai_reply_gemini_base_url',
                'ai_reply_gemini_hydrogen',
                'ai_reply_deepseek_base_url',
                'ai_reply_gemini_socks5',
                'ai_reply_system_persona',
                'ai_reply_quick_instructions',
                'ai_reply_cloudflare_account_id',
                'ai_reply_cloudflare_api_token',
                'ai_reply_cloudflare_model',
                'ai_reply_cloudflare_remark',
            ):
                db.execute("UPDATE settings SET value = '' WHERE key = ?", (key,))
            db.execute("UPDATE settings SET value = 'false' WHERE key = 'ai_reply_enabled'")
            db.execute("UPDATE settings SET value = 'gemini' WHERE key = 'ai_reply_provider'")
            db.execute("UPDATE settings SET value = 'gemini-2.5-flash' WHERE key = 'ai_reply_model'")
            db.commit()

    def test_ai_admin_page_requires_login_and_renders(self):
        anon = self.app.test_client()
        response = anon.get('/ai')
        self.assertIn(response.status_code, (302, 401))

        response = self.client.get('/ai')
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'/ai/pricing', response.data)
        self.assertIn(b'AI', response.data)
        self.assertIn(b'clef-flash', response.data)
        self.assertIn(b'testClefBtn', response.data)
        self.assertIn(b'gemini-4-hydrogen', response.data)
        self.assertIn(b'type="text" id="openaiApiKey"', response.data)
        self.assertIn(b'openaiBaseUrl', response.data)
        self.assertIn(b'openaiRemark', response.data)

    def test_pricing_catalog_pages_and_standard_estimator(self):
        from datetime import date
        from outlook_web.ai.pricing import pricing_catalog, pricing_overview, standard_token_rates

        self.assertIn(self.app.test_client().get('/ai/pricing').status_code, (302, 401))
        self.assertEqual(self.client.get('/ai/pricing?provider=unknown').status_code, 404)
        models = {
            'openai': (b'gpt-6-luna', b'text-embedding-3-large', b'Ultrafast'),
            'gemini': (b'gemini-4-hydrogen', b'gemini-embedding-2', b'gemini-3.5-transcribe'),
            'deepseek': (b'deepseek-flash', b'deepseek-v4-pro', b'$0.225'),
        }
        catalog = pricing_catalog()
        for provider, names in models.items():
            with self.subTest(provider=provider):
                response = self.client.get('/ai/pricing', query_string={'provider': provider})
                self.assertEqual(response.status_code, 200)
                for name in names:
                    self.assertIn(name, response.data)
                if provider in ('gemini', 'deepseek'):
                    self.assertIn(b'id="pricingOverview"', response.data)
                for group in catalog['providers'][provider]['sections']:
                    for table in group['tables']:
                        self.assertTrue(table['rows'])
                        self.assertTrue(all(len(row) == len(table['headers']) for row in table['rows']))
        now = date(2026, 12, 7)
        self.assertEqual(standard_token_rates('openai', 'gpt-6.2-sol', 275000, pricing_date=now),
                         (4000, 200, 5000, 15000))
        self.assertEqual(standard_token_rates('openai', 'gpt-5.6-luna', 2000, pricing_date=now),
                         (200, 20, 250, 1200))
        self.assertEqual(standard_token_rates('gemini', 'gemini-3.6-flash', 1000, pricing_date=now),
                         (750, 75, None, 3750))
        self.assertEqual(standard_token_rates('gemini', 'gemini-3.6-flash', 1000, pricing_date=date(2027, 1, 1)),
                         (1500, 150, None, 7500))
        self.assertEqual(standard_token_rates('deepseek', 'deepseek-flash', 1000, pricing_date=now),
                         (300, 6, None, 1200))
        self.assertIsNone(standard_token_rates('openai', 'gpt-image-2', 1000, pricing_date=now))
        gemini = {row[0]: row[2:5] for row in pricing_overview('gemini')}
        self.assertEqual(gemini['gemini-4-hydrogen'], ('$1.5', '$7.5', '$0.075'))
        self.assertEqual(gemini['gemini-3.8-flash'], ('$0.75', '$3.75', '$0.075'))
        deepseek = {(row[0], row[1]): row[2:5] for row in pricing_overview('deepseek')}
        self.assertEqual(deepseek['deepseek-flash', '峰时'], ('$0.3', '$1.2', '$0.006'))
        self.assertEqual(deepseek['deepseek-flash', '非峰时'], ('$0.15', '$0.6', '$0.003'))

    def test_openai_endpoint_and_remark_are_saved_and_used(self):
        endpoint = '/api/ai/settings'
        response = self.client.put(endpoint, json={
            'enabled': True, 'provider': 'openai', 'openai_api_key': 'gateway-key',
            'openai_base_url': 'https://gateway.example.test/team/v1/',
            'openai_remark': ' Team workspace ',
        })
        self.assertEqual(response.status_code, 200)
        configured = self.client.get(endpoint).json['settings']
        self.assertEqual(configured['openai_base_url'], 'https://gateway.example.test/team/v1')
        self.assertEqual(configured['openai_remark'], 'Team workspace')

        response = Mock(status_code=200)
        response.json.return_value = {'data': [{'id': 'gpt-6-luna'}]}
        with patch('outlook_web.ai.llm.requests.get', return_value=response) as get:
            self.assertEqual(self.client.post(f'{endpoint}/models', json={}).status_code, 200)
        self.assertEqual(get.call_args.args[0], 'https://gateway.example.test/team/v1/models')

        response.json.return_value = {
            'id': 'gateway-response', 'model': 'gpt-6-luna', 'status': 'completed',
            'usage': {'input_tokens': 100, 'output_tokens': 50},
            'output': [{'type': 'message', 'content': [
                {'type': 'output_text', 'text': '{"ok":true,"provider":"openai"}'}
            ]}],
        }
        with patch('outlook_web.ai.llm.requests.post', return_value=response) as post:
            self.assertEqual(self.client.post(f'{endpoint}/test', json={
                'openai_base_url': 'https://preview.example.test',
            }).status_code, 200)
        self.assertEqual(post.call_args.args[0], 'https://preview.example.test/v1/responses')
        self.assertFalse(post.call_args.kwargs['allow_redirects'])
        self.assertEqual(self.client.get(endpoint).json['settings']['openai_base_url'],
                         'https://gateway.example.test/team/v1')
        self.assertIsNone(self.client.get('/api/ai/billing').json['models'][0]['estimated_cost_nanousd'])

        response.json.return_value['output'][0]['content'][0]['text'] = '{"subjectZh":"主题","bodyZh":"正文"}'
        with patch('outlook_web.ai.llm.requests.post', return_value=response) as post:
            self.assertEqual(self.client.post('/api/ai/translate', json={'text': 'Hello'}).status_code, 200)
        self.assertEqual(post.call_args.args[0], 'https://gateway.example.test/team/v1/responses')

        invalid = self.client.put(endpoint, json={'openai_base_url': 'https://gateway.test/v1?key=value'})
        self.assertEqual(invalid.status_code, 400)
        reset = self.client.put(endpoint, json={'openai_base_url': ''})
        self.assertEqual(reset.json['settings']['openai_base_url'], 'https://api.openai.com/v1')

    def test_order_api_settings_are_saved_without_leaking_the_key(self):
        from outlook_web.ai.constants import SETTING_ORDER_API_KEY

        endpoint = '/api/ai/settings'
        page = self.client.get('/ai')
        self.assertEqual(page.status_code, 200)
        self.assertIn('订单接口'.encode(), page.data)
        self.assertIn(b'id="orderApiBaseUrl"', page.data)

        saved = self.client.put(endpoint, json={
            'order_api_base_url': 'https://orders.example.test/',
            'order_api_key': 'order-secret-key',
        })
        self.assertEqual(saved.status_code, 200)
        settings = saved.json['settings']
        self.assertEqual(settings['order_api_base_url'], 'https://orders.example.test')
        self.assertEqual(settings['order_api_key'], 'order-secret-key')
        self.assertTrue(settings['order_api_key_configured'])

        with self.app.app_context():
            self.assertNotEqual(web_outlook_app.get_setting(SETTING_ORDER_API_KEY), 'order-secret-key')
            self.assertEqual(
                web_outlook_app.get_setting_decrypted(SETTING_ORDER_API_KEY),
                'order-secret-key',
            )
        self.assertNotIn(b'order-secret-key', self.client.get('/api/ai/status').data)
        self.assertNotIn(b'order-secret-key', self.app.test_client().get(endpoint).data)

        kept = self.client.put(endpoint, json={'order_api_base_url': 'https://orders.example.test'})
        self.assertEqual(kept.json['settings']['order_api_key'], 'order-secret-key')

        cleared = self.client.put(endpoint, json={'clear_order_api_key': True})
        self.assertEqual(cleared.status_code, 200)
        self.assertEqual(cleared.json['settings']['order_api_key'], '')
        self.assertFalse(cleared.json['settings']['order_api_key_configured'])

        invalid = self.client.put(endpoint, json={
            'order_api_base_url': 'https://orders.example.test/api/open/v1/orders/by-email',
        })
        self.assertEqual(invalid.status_code, 400)

    def test_openai_settings_models_and_reply_use_responses_api(self):
        from outlook_web.ai.constants import ANALYSIS_JSON_EXAMPLE, SETTING_OPENAI_API_KEY
        from outlook_web.ai.service import analyze_email

        endpoint = '/api/ai/settings'
        response = self.client.put(endpoint, json={
            'enabled': True, 'provider': 'openai', 'openai_api_key': 'test-openai-key',
        })
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json['settings']['model'], 'gpt-6-luna')
        self.assertTrue(response.json['settings']['openai_api_key_configured'])
        loaded = self.client.get(endpoint)
        self.assertEqual(loaded.json['settings']['openai_api_key'], 'test-openai-key')
        self.assertIn('no-store', loaded.headers['Cache-Control'])
        self.assertNotIn(b'test-openai-key', self.client.get('/api/ai/status').data)
        self.assertNotIn(b'test-openai-key', self.app.test_client().get(endpoint).data)
        self.assertTrue(self.client.get('/api/ai/status').json['ready'])
        with self.app.app_context():
            self.assertNotEqual(web_outlook_app.get_setting(SETTING_OPENAI_API_KEY), 'test-openai-key')
            self.assertEqual(web_outlook_app.get_setting_decrypted(SETTING_OPENAI_API_KEY), 'test-openai-key')

        model_response = Mock(status_code=200)
        model_response.json.return_value = {'data': [{'id': 'gpt-6-luna', 'owned_by': 'openai'}]}
        with patch('outlook_web.ai.llm.requests.get', return_value=model_response) as get:
            models = self.client.post(f'{endpoint}/models', json={})
        self.assertEqual(models.json['models'][0]['id'], 'gpt-6-luna')
        self.assertEqual(get.call_args.args[0], 'https://api.openai.com/v1/models')

        def output(data):
            response = Mock(status_code=200)
            response.json.return_value = {
                'status': 'completed',
                'id': 'resp_luna_test',
                'model': 'gpt-6-luna',
                'usage': {
                    'input_tokens': 1000, 'output_tokens': 100,
                    'input_tokens_details': {'cached_tokens': 200, 'cache_write_tokens': 100},
                },
                'output': [
                    {'type': 'reasoning', 'summary': []},
                    {'type': 'message', 'content': [{'type': 'output_text', 'text': json.dumps(data)}]},
                ],
            }
            return response

        with patch('outlook_web.ai.llm.requests.post', return_value=output({'ok': True, 'provider': 'openai'})):
            self.assertTrue(self.client.post(f'{endpoint}/test', json={}).json['success'])
        with self.app.app_context(), patch(
            'outlook_web.ai.llm.requests.post', return_value=output(ANALYSIS_JSON_EXAMPLE)
        ) as post:
            result = analyze_email(
                db=web_outlook_app.get_db(),
                settings=web_outlook_app._load_ai_settings(),
                account_email='user@example.com',
                account_id=0,
                message_id='openai-test',
                current_detail={'subject': 'Order update', 'from': 'buyer@example.com', 'body': 'Can you check my order?'},
            )
        self.assertTrue(result['success'])
        self.assertEqual(result['provider'], 'openai')
        self.assertEqual(post.call_args.args[0], 'https://api.openai.com/v1/responses')
        with self.subTest('request configuration'):
            self.assertEqual(post.call_args.kwargs['headers']['Authorization'], 'Bearer test-openai-key')
            body = post.call_args.kwargs['json']
            self.assertEqual(body['text']['format'], {'type': 'json_object'})
            self.assertFalse(body['store'])
            self.assertEqual(body['model'], 'gpt-6-luna')
            self.assertEqual(body['reasoning'], {'effort': 'medium'})
            self.assertEqual(body['max_output_tokens'], 16384)
        billing = self.client.get('/api/ai/billing').json['models']
        self.assertEqual(billing, [{
            'provider': 'openai', 'model': 'gpt-6-luna', 'requests': 1, 'input_tokens': 1000,
            'cached_tokens': 200, 'cache_write_tokens': 100, 'output_tokens': 100,
            'estimated_cost_nanousd': 134_500, 'unpriced_requests': 0,
        }])
        cleared = self.client.put(endpoint, json={'clear_openai_api_key': True})
        self.assertFalse(cleared.json['settings']['openai_api_key_configured'])
        self.assertEqual(cleared.json['settings']['openai_api_key'], '')
        self.assertFalse(self.client.get('/api/ai/status').json['ready'])

    def test_openai_generation_settings_control_each_call_and_respect_model_capability(self):
        endpoint = '/api/ai/settings'
        defaults = self.client.get(endpoint).json['settings']['openai_generation']
        self.assertEqual(defaults, {
            'reasoning_effort': 'medium', 'translation_reasoning_effort': 'low', 'max_output_tokens': 16384,
        })
        saved = {'reasoning_effort': 'high', 'translation_reasoning_effort': 'none', 'max_output_tokens': 24000}
        result = self.client.put(endpoint, json={
            'enabled': True, 'provider': 'openai', 'openai_api_key': 'test-key', 'openai_generation': saved,
        })
        self.assertEqual(result.json['settings']['openai_generation'], saved)
        invalid = self.client.put(endpoint, json={'openai_generation': {'max_output_tokens': 128001}})
        self.assertEqual(invalid.status_code, 400)

        def payload(text):
            return {'status': 'completed', 'output': [
                {'type': 'message', 'content': [{'type': 'output_text', 'text': text}]},
            ]}

        with patch('outlook_web.ai.llm.requests.post') as post:
            post.return_value.status_code = 200
            post.return_value.json.return_value = payload('{"ok":true,"provider":"openai"}')
            test = self.client.post(f'{endpoint}/test', json={
                'model': 'gpt-6.2-sol-2026-12-01',
                'openai_generation': {'reasoning_effort': 'none', 'max_output_tokens': 8000},
            })
            self.assertEqual(test.status_code, 200, test.json)
            self.assertEqual(post.call_args.kwargs['json']['reasoning'], {'effort': 'medium'})
            self.assertEqual(post.call_args.kwargs['json']['max_output_tokens'], 8000)

            for model in ('gpt-4o', 'custom-gateway-model'):
                test = self.client.post(f'{endpoint}/test', json={'model': model})
                self.assertEqual(test.status_code, 200)
                self.assertNotIn('reasoning', post.call_args.kwargs['json'])
            test = self.client.post(f'{endpoint}/test', json={
                'openai_generation': {'reasoning_effort': 'default'},
            })
            self.assertEqual(test.status_code, 200)
            self.assertNotIn('reasoning', post.call_args.kwargs['json'])

            post.return_value.json.return_value = payload('{"subjectZh":"你好","bodyZh":"谢谢"}')
            translated = self.client.post('/api/ai/translate', json={'subject': 'Hello', 'text': 'Thanks'})
            self.assertEqual(translated.json['body_translation'], '谢谢')
            self.assertEqual(post.call_args.kwargs['json']['reasoning'], {'effort': 'none'})
            self.assertEqual(post.call_args.kwargs['json']['max_output_tokens'], 24000)

            post.reset_mock()
            post.return_value.json.side_effect = [
                payload('{"replyText":"Thank you!"}'),
                payload('{"replyTextZh":"谢谢！"}'),
                payload('{"replyText":"Merci","replyTextZh":"谢谢"}'),
            ]
            refined = self.client.post('/api/ai/refine', json={'reply_text': 'Thanks', 'mode': 'politer'})
            self.assertEqual(refined.json['reply']['replyTextZh'], '谢谢！')
            draft_translation = self.client.post('/api/ai/refine', json={
                'reply_text': 'Thanks', 'mode': 'translate', 'target_language': 'fr',
            })
            self.assertEqual(draft_translation.json['reply']['replyText'], 'Merci')
            self.assertEqual([call.kwargs['json']['reasoning']['effort'] for call in post.call_args_list],
                             ['high', 'none', 'none'])
            self.assertTrue(all(call.kwargs['json']['max_output_tokens'] == 24000 for call in post.call_args_list))

        self.assertEqual(self.client.get(endpoint).json['settings']['openai_generation'], saved)

    def test_openai_billing_counts_incomplete_and_unpriced_responses(self):
        endpoint = '/api/ai/settings/test'
        response = Mock(status_code=200)
        payload = {
            'id': 'resp_incomplete', 'model': 'gpt-6-luna', 'status': 'incomplete',
            'incomplete_details': {'reason': 'max_output_tokens'},
            'usage': {'input_tokens': 273_000, 'output_tokens': 200},
        }
        response.json.side_effect = [payload, dict(payload, id='resp_unknown', model='other-model')]
        with patch('outlook_web.ai.llm.requests.post', return_value=response):
            for _ in range(2):
                result = self.client.post(endpoint, json={'provider': 'openai', 'openai_api_key': 'test-key'})
                self.assertEqual(result.status_code, 400)
        rows = {row['model']: row for row in self.client.get('/api/ai/billing').json['models']}
        self.assertEqual(rows['gpt-6-luna']['estimated_cost_nanousd'], 54_750_000)
        self.assertIsNone(rows['other-model']['estimated_cost_nanousd'])
        self.assertEqual(rows['other-model']['unpriced_requests'], 1)

    def test_other_providers_and_models_record_usage_and_fill_unpriced_calls(self):
        variants = [
            ('gemini', 'gemini-2.5-flash', {
                'responseId': 'google-usage-1', 'modelVersion': 'gemini-2.5-flash',
                'usageMetadata': {'promptTokenCount': 1000, 'cachedContentTokenCount': 200,
                                  'candidatesTokenCount': 50, 'thoughtsTokenCount': 50},
                'candidates': [{'content': {'parts': [{'text': '{}'}]}}],
            }),
            ('deepseek', 'deepseek-flash', {
                'id': 'deepseek-usage-1', 'model': 'DeepSeek-V4.1-Flash-1017',
                'usage': {'prompt_tokens': 1000, 'prompt_cache_hit_tokens': 200, 'completion_tokens': 100},
                'choices': [{'message': {'content': '{}'}}],
            }),
            ('openai', 'gpt-5-mini', {
                'id': 'openai-mini-usage-1', 'model': 'gpt-5-mini-2025-08-07', 'status': 'completed',
                'usage': {'input_tokens': 1000, 'input_tokens_details': {'cached_tokens': 200},
                          'output_tokens': 100},
                'output': [{'type': 'message', 'content': [
                    {'type': 'output_text', 'text': '{"ok":true,"provider":"openai"}'}
                ]}],
            }),
        ]
        for provider, model, payload in variants:
            with self.subTest(provider=provider):
                response = Mock(status_code=200)
                response.json.return_value = payload
                with patch('outlook_web.ai.llm.requests.post', return_value=response):
                    result = self.client.post('/api/ai/settings/test', json={
                        'provider': provider, 'model': model, f'{provider}_api_key': 'test-key',
                    })
                self.assertEqual(result.status_code, 200)
        rows = {row['provider']: row for row in self.client.get('/api/ai/billing').json['models']}
        self.assertEqual(rows['gemini']['output_tokens'], 100)
        self.assertEqual(rows['gemini']['estimated_cost_nanousd'], 496_000)
        self.assertEqual(rows['deepseek']['estimated_cost_nanousd'], 361_200)
        self.assertEqual(rows['openai']['estimated_cost_nanousd'], 405_000)

        response = Mock(status_code=200)
        response.json.return_value = dict(variants[1][2], id='custom-usage', model='private-model')
        with patch('outlook_web.ai.llm.requests.post', return_value=response):
            result = self.client.post('/api/ai/settings/test', json={
                'provider': 'deepseek', 'model': 'private-model', 'deepseek_api_key': 'test-key',
                'deepseek_base_url': 'https://example.test',
            })
        self.assertEqual(result.status_code, 200)
        price_data = {'provider': 'deepseek', 'model': 'private-model', 'input_rate': '1',
                      'cached_rate': '0.0625', 'cache_write_rate': '0', 'output_rate': '2'}
        self.assertEqual(self.client.put('/api/ai/billing/rates', json=price_data).status_code, 200)
        billing = self.client.get('/api/ai/billing').json
        rows = {row['model']: row for row in billing['models']}
        self.assertEqual(rows['private-model']['estimated_cost_nanousd'], 1_012_500)
        self.assertEqual(rows['private-model']['unpriced_requests'], 0)
        self.assertEqual(billing['rates'][0]['input_rate'], 1)

    def test_hydrogen_uses_independent_thinking_levels_for_reply_and_translation(self):
        initial = self.client.get('/api/ai/settings').get_json()['settings']
        self.assertEqual(initial['gemini_hydrogen'], {
            'thinking_level': 'medium', 'translation_thinking_level': 'low', 'max_output_tokens': 16384,
        })
        saved = {'thinking_level': 'high', 'translation_thinking_level': 'medium', 'max_output_tokens': 32768}
        response = self.client.put('/api/ai/settings', json={
            'enabled': True,
            'model': 'gemini-4-hydrogen',
            'gemini_api_key': 'test-key',
            'gemini_hydrogen': saved,
        })
        self.assertEqual(response.status_code, 200)
        invalid = self.client.put('/api/ai/settings', json={
            'model': 'gemini-2.5-flash',
            'gemini_hydrogen': {'thinking_level': 'high', 'max_output_tokens': 64},
        })
        self.assertEqual(invalid.status_code, 400)
        invalid = self.client.put('/api/ai/settings', json={
            'gemini_hydrogen': {**saved, 'translation_thinking_level': 'minimal'},
        })
        self.assertEqual(invalid.status_code, 400)

        with patch('outlook_web.ai.llm.requests.post') as post:
            post.return_value.status_code = 200
            post.return_value.json.return_value = {
                'candidates': [{
                    'finishReason': 'STOP',
                    'content': {'parts': [{'text': '{"ok":true,"provider":"gemini"}'}]},
                }],
            }
            test = self.client.post('/api/ai/settings/test', json={
                'gemini_hydrogen': {'thinking_level': 'low', 'max_output_tokens': 8192},
            })
            self.assertEqual(test.status_code, 200, test.get_json())
            config = post.call_args.kwargs['json']['generationConfig']
            self.assertEqual(config['thinkingConfig'], {'thinkingLevel': 'LOW'})
            self.assertEqual(config['maxOutputTokens'], 8192)
            self.assertNotIn('temperature', config)

            candidate = post.return_value.json.return_value['candidates'][0]
            candidate['content']['parts'][0]['text'] = '{"subjectZh":"你好","bodyZh":"谢谢"}'
            translation = self.client.post('/api/ai/translate', json={'subject': 'Hello', 'text': 'Thanks'})
            self.assertEqual(translation.get_json()['body_translation'], '谢谢')
            self.assertIn('/gemini-4-hydrogen:generateContent', post.call_args.args[0])
            config = post.call_args.kwargs['json']['generationConfig']
            self.assertEqual(config['thinkingConfig'], {'thinkingLevel': 'MEDIUM'})
            self.assertEqual(config['maxOutputTokens'], 32768)
            self.assertIn('responseSchema', config)

            candidate['finishReason'] = 'MAX_TOKENS'
            truncated = self.client.post('/api/ai/translate', json={'subject': 'Hello', 'text': 'Thanks'})
            self.assertIn('MAX_TOKENS', truncated.get_json()['error'])

            post.reset_mock()
            post.return_value.json.side_effect = [
                {'candidates': [{'content': {'parts': [{'text': '{"replyText":"Thanks!"}'}]}}]},
                {'candidates': [{'content': {'parts': [{'text': '{"replyTextZh":"谢谢！"}'}]}}]},
            ]
            refine = self.client.post('/api/ai/refine', json={'reply_text': 'Thanks', 'mode': 'politer'})
            self.assertTrue(refine.get_json()['success'], refine.get_json())
            self.assertEqual(refine.get_json()['reply']['replyTextZh'], '谢谢！')
            self.assertEqual(
                [call.kwargs['json']['generationConfig']['thinkingConfig']['thinkingLevel'] for call in post.call_args_list],
                ['HIGH', 'MEDIUM'],
            )
            self.assertTrue(all(
                call.kwargs['json']['generationConfig']['maxOutputTokens'] == 32768 for call in post.call_args_list
            ))

            post.return_value.json.side_effect = None
            post.return_value.json.return_value = {
                'candidates': [{'content': {'parts': [{'text': '{"replyText":"Merci","replyTextZh":"谢谢"}'}]}}],
            }
            translated_reply = self.client.post('/api/ai/refine', json={
                'reply_text': 'Thanks', 'mode': 'translate', 'target_language': 'fr',
            })
            self.assertEqual(translated_reply.get_json()['reply']['replyText'], 'Merci')
            config = post.call_args.kwargs['json']['generationConfig']
            self.assertEqual(config['thinkingConfig'], {'thinkingLevel': 'MEDIUM'})

        current = self.client.get('/api/ai/settings').get_json()['settings']
        self.assertEqual(current['gemini_hydrogen'], saved)

    def test_deepseek_generation_settings_apply_to_supported_models(self):
        endpoint = '/api/ai/settings'
        self.assertEqual(self.client.get(endpoint).json['settings']['deepseek_generation'], {
            'reasoning_effort': 'high', 'translation_reasoning_effort': 'low', 'max_output_tokens': 16384,
        })
        configured = {'reasoning_effort': 'max', 'translation_reasoning_effort': 'none',
                      'max_output_tokens': 24000}
        saved = self.client.put(endpoint, json={
            'enabled': True, 'provider': 'openai', 'deepseek_api_key': 'ds-test',
            'deepseek_generation': configured,
            'gemini_hydrogen': {'thinking_level': 'high', 'max_output_tokens': 8192},
        })
        self.assertEqual(saved.json['settings']['provider'], 'openai')
        self.assertEqual(saved.json['settings']['deepseek_generation'], configured)
        self.assertEqual(saved.json['settings']['gemini_hydrogen']['thinking_level'], 'high')
        invalid = self.client.put(endpoint, json={'deepseek_generation': {'reasoning_effort': 'medium'}})
        self.assertEqual(invalid.status_code, 400)
        self.client.put(endpoint, json={'provider': 'deepseek', 'model': 'deepseek-flash'})

        with patch('outlook_web.ai.llm.requests.post') as post:
            post.return_value.status_code = 200
            completion = {'finish_reason': 'stop', 'message': {'content': '{"ok":true}'}}
            post.return_value.json.return_value = {'choices': [completion]}
            response = self.client.post(f'{endpoint}/test', json={})
            self.assertEqual(response.status_code, 200)
            body = post.call_args.kwargs['json']
            self.assertEqual(body['reasoning_effort'], 'max')
            self.assertEqual(body['max_tokens'], 24000)
            self.assertNotIn('temperature', body)

            completion['message']['content'] = '{"subjectZh":"测试","bodyZh":"谢谢"}'
            translated = self.client.post('/api/ai/translate', json={'text': 'Thanks'})
            self.assertEqual(translated.json['body_translation'], '谢谢')
            body = post.call_args.kwargs['json']
            self.assertEqual(body['reasoning_effort'], 'none')
            self.assertEqual(body['max_tokens'], 24000)
            self.assertEqual(self.client.post(f'{endpoint}/test', json={'model': 'deepseek-chat'}).status_code, 200)
            self.assertNotIn('reasoning_effort', post.call_args.kwargs['json'])
            self.assertEqual(post.call_args.kwargs['json']['max_tokens'], 64)

    def test_hydrogen_legacy_settings_keep_reply_level_and_output_cap(self):
        legacy = {'thinking_level': 'xhigh', 'max_output_tokens': 8192}
        with self.app.app_context():
            web_outlook_app.set_setting('ai_reply_gemini_hydrogen', json.dumps(legacy))
        current = self.client.get('/api/ai/settings').get_json()['settings']['gemini_hydrogen']
        self.assertEqual(current, {**legacy, 'translation_thinking_level': 'low'})

        self.client.put('/api/ai/settings', json={'gemini_hydrogen': {**legacy, 'translation_thinking_level': 'high'}})
        updated = {**legacy, 'thinking_level': 'medium'}
        response = self.client.put('/api/ai/settings', json={'gemini_hydrogen': updated})
        self.assertEqual(response.get_json()['settings']['gemini_hydrogen'], {
            **updated, 'translation_thinking_level': 'high',
        })

    def test_settings_encrypt_mask_preserve_and_provider_switch(self):
        response = self.client.put('/api/ai/settings', json={
            'enabled': True,
            'provider': 'deepseek',
            'model': 'deepseek-chat',
            'deepseek_api_key': 'ds-secret',
            'gemini_api_key': 'gm-secret',
        })
        payload = response.get_json()
        self.assertTrue(payload['success'], payload)
        settings = payload['settings']
        self.assertTrue(settings['enabled'])
        self.assertEqual(settings['provider'], 'deepseek')
        self.assertTrue(settings['deepseek_api_key_configured'])
        self.assertTrue(settings['gemini_api_key_configured'])
        self.assertEqual(settings['deepseek_api_key'], 'ds-secret')
        self.assertEqual(settings['gemini_api_key'], 'gm-secret')

        with self.app.app_context():
            raw = web_outlook_app.get_setting('ai_reply_deepseek_api_key')
            self.assertNotEqual(raw, 'ds-secret')
            self.assertEqual(web_outlook_app.get_setting_decrypted('ai_reply_deepseek_api_key'), 'ds-secret')

        preserve = self.client.put('/api/ai/settings', json={
            'provider': 'gemini',
            'deepseek_api_key': '',
        })
        self.assertTrue(preserve.get_json()['success'])
        with self.app.app_context():
            self.assertEqual(web_outlook_app.get_setting_decrypted('ai_reply_deepseek_api_key'), 'ds-secret')

        clear = self.client.put('/api/ai/settings', json={'clear_deepseek_api_key': True})
        self.assertTrue(clear.get_json()['success'])
        with self.app.app_context():
            self.assertEqual(web_outlook_app.get_setting_decrypted('ai_reply_deepseek_api_key'), '')

        remarks = self.client.put('/api/ai/settings', json={
            'gemini_remark': '主 Key / gemini-3.8-flash',
            'deepseek_remark': '备用',
        })
        remark_settings = remarks.get_json()['settings']
        self.assertEqual(remark_settings['gemini_remark'], '主 Key / gemini-3.8-flash')
        self.assertEqual(remark_settings['deepseek_remark'], '备用')

    def test_quick_instructions_default_and_save(self):
        status = self.client.get('/api/ai/status').get_json()
        self.assertEqual(status['quick_instructions'], [
            {'label': '指令一', 'text': '根据邮箱和姓名无法匹配订单'},
        ])

        saved = self.client.put('/api/ai/settings', json={
            'quick_instructions': [
                {'label': '无法匹配', 'text': '根据邮箱和姓名无法匹配订单'},
                {'label': '', 'text': 'xxxxx'},
                {'label': '空内容', 'text': '  '},
            ],
        }).get_json()
        self.assertEqual(saved['settings']['quick_instructions'], [
            {'label': '无法匹配', 'text': '根据邮箱和姓名无法匹配订单'},
            {'label': '指令二', 'text': 'xxxxx'},
        ])
        status = self.client.get('/api/ai/status').get_json()
        self.assertEqual(status['quick_instructions'], [
            {'label': '无法匹配', 'text': '根据邮箱和姓名无法匹配订单'},
            {'label': '指令二', 'text': 'xxxxx'},
        ])

        cleared = self.client.put('/api/ai/settings', json={'quick_instructions': []}).get_json()
        self.assertEqual(cleared['settings']['quick_instructions'], [])
        status = self.client.get('/api/ai/status').get_json()
        self.assertEqual(status['quick_instructions'], [])

    def test_list_available_models_endpoint(self):
        self.client.put('/api/ai/settings', json={
            'provider': 'gemini',
            'gemini_api_key': 'gm-secret',
        })

        with patch('outlook_web.ai.llm.list_gemini_models') as mock_list:
            mock_list.return_value = [
                {'id': 'gemini-2.5-flash', 'display_name': 'Gemini 2.5 Flash', 'description': ''},
                {'id': 'gemini-2.0-flash', 'display_name': 'Gemini 2.0 Flash', 'description': ''},
            ]
            response = self.client.post('/api/ai/settings/models', json={'provider': 'gemini'})
        payload = response.get_json()
        self.assertTrue(payload['success'], payload)
        self.assertEqual(payload['provider'], 'gemini')
        self.assertEqual(payload['count'], 2)
        self.assertEqual(payload['models'][0]['id'], 'gemini-2.5-flash')
        mock_list.assert_called_once()
        self.assertEqual(mock_list.call_args.kwargs.get('api_key'), 'gm-secret')

        missing = self.client.post('/api/ai/settings/models', json={
            'provider': 'deepseek',
            'deepseek_api_key': '',
        })
        missing_payload = missing.get_json()
        self.assertFalse(missing_payload['success'])
        self.assertIn('DeepSeek API Key', missing_payload.get('error') or '')

    def test_map_gemini_error_messages(self):
        from outlook_web.ai.llm import _map_gemini_error

        high_demand = _map_gemini_error(
            'This model is currently experiencing high demand. Spikes in demand are usually temporary. Please try again later.'
        )
        self.assertIn('请求量过高', high_demand)
        self.assertIn('gemini-2.5-flash', high_demand)

        quota = _map_gemini_error(
            'You exceeded your current quota, please check your plan and billing details. '
            'Metric: generativelanguage.googleapis.com/generate_content_free_tier_requests, Limit: 20, '
            'Model: gemini-3.7-flash. Please retry in 58.454115043s.'
        )
        self.assertIn('配额', quota)
        self.assertIn('gemini-3.7-flash', quota)
        self.assertIn('58 秒', quota)
        self.assertIn('20', quota)

    def test_list_gemini_and_deepseek_model_parsers(self):
        from outlook_web.ai import llm as ai_llm

        class FakeResponse:
            def __init__(self, status_code, payload):
                self.status_code = status_code
                self._payload = payload

            def json(self):
                return self._payload

        with patch('outlook_web.ai.llm.requests.get') as mock_get:
            mock_get.return_value = FakeResponse(200, {
                'models': [
                    {
                        'name': 'models/gemini-2.5-flash',
                        'displayName': 'Gemini 2.5 Flash',
                        'supportedGenerationMethods': ['generateContent'],
                    },
                    {
                        'name': 'models/embedding-001',
                        'displayName': 'Embedding',
                        'supportedGenerationMethods': ['embedContent'],
                    },
                ],
            })
            gemini_models = ai_llm.list_gemini_models(api_key='k', base_url='https://example.invalid')
        self.assertEqual([m['id'] for m in gemini_models], ['gemini-2.5-flash'])

        with patch('outlook_web.ai.llm.requests.get') as mock_get:
            mock_get.return_value = FakeResponse(200, {
                'data': [
                    {'id': 'deepseek-reasoner', 'owned_by': 'deepseek'},
                    {'id': 'deepseek-chat', 'owned_by': 'deepseek'},
                ],
            })
            deepseek_models = ai_llm.list_deepseek_models(api_key='k', base_url='https://example.invalid')
        self.assertEqual([m['id'] for m in deepseek_models], ['deepseek-chat', 'deepseek-reasoner'])

    def test_knowledge_and_rules_crud(self):
        create_k = self.client.post('/api/ai/knowledge', json={
            'title': '退款政策',
            'content': '未发货可退款，需人工确认订单状态。',
            'keywords': ['退款', 'refund'],
            'priority': 10,
        })
        self.assertTrue(create_k.get_json()['success'], create_k.get_json())
        entry_id = create_k.get_json()['entry']['id']

        listed = self.client.get('/api/ai/knowledge').get_json()
        self.assertEqual(len(listed['entries']), 1)

        updated = self.client.put(f'/api/ai/knowledge/{entry_id}', json={
            'title': '退款政策',
            'content': '更新后的内容',
            'keywords': ['退款'],
            'enabled': False,
        })
        self.assertTrue(updated.get_json()['success'])
        self.assertFalse(updated.get_json()['entry']['enabled'])

        create_r = self.client.post('/api/ai/rules', json={
            'version_label': 'refund-careful',
            'instruction': '遇到退款先核对订单，不要直接承诺。',
            'keywords': ['退款', 'refund'],
            'forbidden_phrases': ['已经退款'],
            'risk_level': 'yellow',
            'status': 'published',
        })
        self.assertTrue(create_r.get_json()['success'], create_r.get_json())

        test = self.client.post('/api/ai/rules/test', json={'text': '我想退款'})
        test_payload = test.get_json()
        self.assertTrue(test_payload['success'])
        self.assertGreaterEqual(len(test_payload['matched_rules']), 1)

        deleted = self.client.delete(f'/api/ai/knowledge/{entry_id}')
        self.assertTrue(deleted.get_json()['success'])

    def test_analyze_requires_enabled_and_key(self):
        response = self.client.post('/api/ai/analyze', json={
            'email': 'a@example.com',
            'message_id': 'mid-1',
            'context_scope': 'current',
        })
        payload = response.get_json()
        self.assertFalse(payload['success'])

    def test_output_guards_replace_forbidden_commitment(self):
        from outlook_web.ai.rules import apply_output_guards

        guarded = apply_output_guards(
            {
                'replyText': 'Your full refund has been approved already. 已经批准退款',
                'replyTextZh': '已批准退款',
                'riskLevel': 'green',
                'riskReasons': [],
                'matchedRuleIds': [],
                'matchedKnowledgeIds': [],
                'missingFacts': ['orderStatus'],
                'internalAdviceZh': '',
                'intent': 'refund',
                'requiresHumanConfirmation': False,
                'summaryZh': '退款',
                'sourceLanguage': 'en',
                'replyLanguage': 'en',
                'confidence': 0.9,
            },
            source_text='I want a refund',
            matched_rules=[{
                'id': 1,
                'forbidden_phrases': ['approved'],
                'risk_level': 'yellow',
            }],
        )
        self.assertIn('check the details first', guarded['replyText'].lower())
        self.assertEqual(guarded['riskLevel'], 'yellow')
        self.assertTrue(guarded['requiresHumanConfirmation'])

    def test_analyze_success_with_mocked_llm(self):
        self.client.put('/api/ai/settings', json={
            'enabled': True,
            'provider': 'deepseek',
            'model': 'deepseek-chat',
            'deepseek_api_key': 'ds-secret',
        })

        with self.app.app_context():
            db = web_outlook_app.get_db()
            db.execute(
                '''
                INSERT INTO accounts (email, client_id, refresh_token, account_type, status)
                VALUES (?, ?, ?, 'outlook', 'active')
                ''',
                ('user@example.com', 'cid', 'token'),
            )
            db.commit()

        analysis = {
            'sourceLanguage': 'en',
            'summaryZh': '客户询问状态',
            'intent': 'general_question',
            'riskLevel': 'green',
            'riskReasons': [],
            'matchedRuleIds': [],
            'matchedKnowledgeIds': [],
            'missingFacts': [],
            'internalAdviceZh': '直接回复',
            'replyLanguage': 'en',
            'replyText': 'Thanks, we will check and reply.',
            'replyTextZh': '感谢，我们会核实后回复。',
            'confidence': 0.8,
            'requiresHumanConfirmation': False,
        }

        with patch.object(
            web_outlook_app,
            'fetch_email_detail_for_account',
            side_effect=AssertionError('AI analyze must not remote-fetch email detail'),
        ), patch('outlook_web.ai.service.call_structured_model', return_value=json.dumps(analysis)):
            response = self.client.post('/api/ai/analyze', json={
                'email': 'user@example.com',
                'message_id': 'msg-1',
                'context_scope': 'current',
                'email_detail': {
                    'id': 'msg-1',
                    'subject': 'Hello',
                    'from': 'customer@example.com',
                    'body': 'Any update?',
                    'body_type': 'text',
                },
            })

        payload = response.get_json()
        self.assertTrue(payload['success'], payload)
        self.assertEqual(payload.get('detail_source'), 'client')
        self.assertEqual(payload['analysis']['replyText'], analysis['replyText'])
        self.assertEqual(payload['meta']['context_scope'], 'current')

        status = self.client.get('/api/ai/status').get_json()
        self.assertTrue(status['ready'])

    def test_analyze_uses_local_retention_and_never_remote_fetch(self):
        self.client.put('/api/ai/settings', json={
            'enabled': True,
            'provider': 'deepseek',
            'model': 'deepseek-chat',
            'deepseek_api_key': 'ds-secret',
        })

        with self.app.app_context():
            db = web_outlook_app.get_db()
            db.execute(
                '''
                INSERT INTO accounts (email, client_id, refresh_token, account_type, status)
                VALUES (?, ?, ?, 'outlook', 'active')
                ''',
                ('user2@example.com', 'cid', 'token'),
            )
            account_id = db.execute(
                "SELECT id FROM accounts WHERE email = ?",
                ('user2@example.com',),
            ).fetchone()['id']
            db.execute(
                '''
                INSERT INTO retained_normal_mail_messages (
                    account_id, folder, provider_message_id, id_mode, subject, sender,
                    recipients, received_at, received_at_sort, body, body_type, body_preview,
                    body_cached, list_cached
                ) VALUES (?, 'inbox', ?, '', ?, ?, ?, ?, 1, ?, 'text', ?, 1, 1)
                ''',
                (
                    account_id,
                    'msg-local-1',
                    'Need update',
                    'customer@example.com',
                    'user2@example.com',
                    '2026-01-01 10:00:00',
                    'Any update on my order?',
                    'Any update on my order?',
                ),
            )
            db.commit()

        analysis = {
            'sourceLanguage': 'en',
            'summaryZh': '客户询问更新',
            'intent': 'general_question',
            'riskLevel': 'green',
            'riskReasons': [],
            'matchedRuleIds': [],
            'matchedKnowledgeIds': [],
            'missingFacts': [],
            'internalAdviceZh': '',
            'replyLanguage': 'en',
            'replyText': 'Thanks for the update request.',
            'replyTextZh': '感谢您的更新询问。',
            'confidence': 0.7,
            'requiresHumanConfirmation': False,
        }

        with patch.object(
            web_outlook_app,
            'fetch_email_detail_for_account',
            side_effect=AssertionError('AI analyze must not remote-fetch email detail'),
        ), patch('outlook_web.ai.service.call_structured_model', return_value=json.dumps(analysis)):
            response = self.client.post('/api/ai/analyze', json={
                'email': 'user2@example.com',
                'message_id': 'msg-local-1',
                'context_scope': 'current',
            })

        payload = response.get_json()
        self.assertTrue(payload['success'], payload)
        self.assertEqual(payload.get('detail_source'), 'local')
        self.assertEqual(payload['analysis']['replyText'], analysis['replyText'])

    def test_ai_translate_requires_enabled(self):
        response = self.client.post('/api/ai/translate', json={
            'subject': 'Hello',
            'text': 'How are you?',
        })
        payload = response.get_json()
        self.assertFalse(payload['success'])
        self.assertIn('AI', payload.get('error') or '')

    def test_ai_translate_success_with_mocked_llm(self):
        self.client.put('/api/ai/settings', json={
            'enabled': True,
            'provider': 'gemini',
            'model': 'gemini-2.5-flash',
            'gemini_api_key': 'gm-test-key',
        })
        translated = {
            'subjectZh': '你好',
            'bodyZh': '你好吗？',
        }
        with patch('outlook_web.ai.service.call_structured_model', return_value=json.dumps(translated)):
            response = self.client.post('/api/ai/translate', json={
                'subject': 'Hello',
                'text': 'How are you?',
            })
        payload = response.get_json()
        self.assertTrue(payload['success'], payload)
        self.assertEqual(payload['provider'], 'gemini')
        self.assertEqual(payload['subject_translation'], '你好')
        self.assertEqual(payload['body_translation'], '你好吗？')
        self.assertEqual(payload['translation'], '你好\n\n你好吗？')

    def test_operator_instruction_is_not_rewritten_as_check_first(self):
        from outlook_web.ai.prompts import build_analysis_prompt, build_refine_prompt
        from outlook_web.ai.rules import apply_output_guards

        analysis_prompt = build_analysis_prompt(
            context={'currentEmail': {'subject': 'Where is my order'}},
            rules=[],
            knowledge_entries=[],
            operator_instruction='核实了物流情况，我会为 bronze cat 办理退款',
        )
        self.assertIn('Operator instruction: 核实了物流情况，我会为 bronze cat 办理退款', analysis_prompt)
        self.assertIn('Do not replace it with a generic "I will check first" investigation reply.', analysis_prompt)
        self.assertNotIn('must never claim unverified refunds', analysis_prompt)

        refine_prompt = build_refine_prompt(
            mode='custom',
            current_text='Let me check the details first.',
            target_language='en',
            analysis={'riskLevel': 'yellow', 'missingFacts': ['tracking']},
            instruction='核实了物流情况，我会为 bronze cat 办理退款',
        )
        self.assertIn('operator-confirmed', refine_prompt)
        self.assertNotIn('If the instruction asks for an unverified commitment', refine_prompt)

        guarded = apply_output_guards(
            {
                'replyText': 'Your full refund has been approved already.',
                'replyTextZh': '已批准退款',
                'riskLevel': 'yellow',
                'riskReasons': [],
                'matchedRuleIds': [],
                'matchedKnowledgeIds': [],
                'missingFacts': ['tracking'],
                'internalAdviceZh': '',
                'intent': 'refund',
                'requiresHumanConfirmation': True,
                'summaryZh': '退款',
                'sourceLanguage': 'en',
                'replyLanguage': 'en',
                'confidence': 0.9,
            },
            source_text='I want a refund',
            matched_rules=[],
            operator_instruction='核实了物流情况，我会办理退款',
        )
        self.assertIn('refund has been approved', guarded['replyText'].lower())

    def test_cloudflare_clef_settings_encrypt_mask_preserve_and_clear(self):
        response = self.client.put('/api/ai/settings', json={
            'cloudflare_account_id': 'acc-123',
            'cloudflare_api_token': 'cf-secret-token',
            'cloudflare_model': 'clef-flash',
            'cloudflare_remark': 'Workers AI',
        })
        payload = response.get_json()
        self.assertTrue(payload['success'], payload)
        settings = payload['settings']
        self.assertEqual(settings['cloudflare_account_id'], 'acc-123')
        self.assertEqual(settings['cloudflare_model'], 'clef-flash')
        self.assertEqual(settings['cloudflare_remark'], 'Workers AI')
        self.assertTrue(settings['cloudflare_api_token_configured'])
        self.assertTrue(settings['cloudflare_clef_configured'])
        self.assertEqual(settings['cloudflare_api_token'], 'cf-secret-token')
        self.assertEqual(settings['cloudflare_api_token_masked'], '********')

        with self.app.app_context():
            raw = web_outlook_app.get_setting('ai_reply_cloudflare_api_token')
            self.assertNotEqual(raw, 'cf-secret-token')
            self.assertEqual(
                web_outlook_app.get_setting_decrypted('ai_reply_cloudflare_api_token'),
                'cf-secret-token',
            )

        preserve = self.client.put('/api/ai/settings', json={
            'cloudflare_account_id': 'acc-123',
            'cloudflare_api_token': '',
        })
        self.assertTrue(preserve.get_json()['success'])
        with self.app.app_context():
            self.assertEqual(
                web_outlook_app.get_setting_decrypted('ai_reply_cloudflare_api_token'),
                'cf-secret-token',
            )

        status = self.client.get('/api/ai/status').get_json()
        self.assertTrue(status['cloudflare_clef_configured'])
        self.assertNotIn('cloudflare_api_token', status)
        self.assertNotIn('cloudflare_account_id', status)

        invalid = self.client.put('/api/ai/settings', json={'cloudflare_model': 'llama-3'})
        self.assertEqual(invalid.status_code, 400)
        self.assertFalse(invalid.get_json()['success'])

        clear = self.client.put('/api/ai/settings', json={'clear_cloudflare_api_token': True})
        self.assertTrue(clear.get_json()['success'])
        cleared = clear.get_json()['settings']
        self.assertFalse(cleared['cloudflare_api_token_configured'])
        self.assertFalse(cleared['cloudflare_clef_configured'])
        with self.app.app_context():
            self.assertEqual(web_outlook_app.get_setting_decrypted('ai_reply_cloudflare_api_token'), '')

    def test_clef_test_endpoint_uses_saved_credentials(self):
        missing = self.client.post('/api/ai/settings/clef-test', json={})
        self.assertEqual(missing.status_code, 400)
        self.assertIn('Cloudflare', missing.get_json().get('error') or '')

        self.client.put('/api/ai/settings', json={
            'cloudflare_account_id': 'acc-123',
            'cloudflare_api_token': 'cf-secret-token',
            'cloudflare_model': 'clef-flash',
        })

        with patch('outlook_web.ai.clef.call_clef') as mock_call:
            mock_call.return_value = {
                'model': 'clef-flash',
                'answers': {'ok': 0.92},
                'usage': {},
            }
            response = self.client.post('/api/ai/settings/clef-test', json={})
        payload = response.get_json()
        self.assertTrue(payload['success'], payload)
        self.assertEqual(payload['model'], 'clef-flash')
        self.assertEqual(payload['answers']['ok'], 0.92)
        mock_call.assert_called_once()
        self.assertEqual(mock_call.call_args.kwargs['account_id'], 'acc-123')
        self.assertEqual(mock_call.call_args.kwargs['api_token'], 'cf-secret-token')
        self.assertEqual(mock_call.call_args.kwargs['model'], 'clef-flash')
        self.assertEqual(mock_call.call_args.kwargs['state'], 'ping')

        with patch('outlook_web.ai.clef.call_clef') as mock_call:
            mock_call.return_value = {
                'model': 'clef',
                'answers': {'ok': 0.5},
                'usage': {},
            }
            override = self.client.post('/api/ai/settings/clef-test', json={
                'cloudflare_account_id': 'acc-override',
                'cloudflare_api_token': 'tok-override',
                'cloudflare_model': 'clef',
            })
        self.assertTrue(override.get_json()['success'])
        self.assertEqual(mock_call.call_args.kwargs['account_id'], 'acc-override')
        self.assertEqual(mock_call.call_args.kwargs['api_token'], 'tok-override')
        self.assertEqual(mock_call.call_args.kwargs['model'], 'clef')


class ClefClientTestCase(unittest.TestCase):
    class FakeResponse:
        def __init__(self, status_code, payload):
            self.status_code = status_code
            self._payload = payload

        def json(self):
            return self._payload

    def test_validate_questions_and_model(self):
        from outlook_web.ai.clef import validate_clef_questions
        from outlook_web.ai.constants import normalize_clef_model

        self.assertEqual(normalize_clef_model(''), 'clef-flash')
        self.assertEqual(normalize_clef_model('@cf/cloudflare/clef'), 'clef')
        with self.assertRaises(ValueError):
            normalize_clef_model('llama-3')

        ok = validate_clef_questions({
            'urgent': {'type': 'noul', 'instructions': 'Is this urgent?'},
            'team': {
                'type': 'choice',
                'criteria': {'billing': 'Payments', 'technical': 'Outages'},
            },
            'severity': {'type': 'score', 'criteria': ['Low', 'High']},
        })
        self.assertEqual(ok['urgent']['type'], 'noul')
        with self.assertRaises(ValueError):
            validate_clef_questions({})
        with self.assertRaises(ValueError):
            validate_clef_questions({'bad id': {'type': 'noul'}})
        with self.assertRaises(ValueError):
            validate_clef_questions({'team': {'type': 'choice', 'criteria': {}}})
        with self.assertRaises(ValueError):
            validate_clef_questions({'severity': {'type': 'score', 'criteria': ['only-one']}})
        with self.assertRaises(ValueError):
            validate_clef_questions({f'q{i}': {'type': 'noul'} for i in range(65)})

    def test_call_clef_unwraps_v4_envelope(self):
        from outlook_web.ai.clef import call_clef

        with patch('outlook_web.ai.clef.requests.post') as mock_post:
            mock_post.return_value = self.FakeResponse(200, {
                'success': True,
                'errors': [],
                'result': {
                    'model': 'clef-flash',
                    'answers': {'ok': 0.91},
                    'usage': {'prompt_tokens': 12},
                },
            })
            result = call_clef(
                account_id='acc-123',
                api_token='tok',
                state='ping',
                questions={'ok': {'type': 'noul', 'instructions': 'Is this a connectivity test?'}},
            )
        self.assertEqual(result['answers']['ok'], 0.91)
        self.assertEqual(result['usage']['prompt_tokens'], 12)
        url = mock_post.call_args.args[0]
        self.assertIn('/accounts/acc-123/ai/run/@cf/cloudflare/clef-flash', url)
        self.assertEqual(mock_post.call_args.kwargs['json']['model'], 'clef-flash')
        self.assertEqual(
            mock_post.call_args.kwargs['headers']['Authorization'],
            'Bearer tok',
        )

    def test_call_clef_unwraps_nested_response_and_maps_auth_error(self):
        from outlook_web.ai.clef import call_clef, map_clef_error

        self.assertIn('鉴权失败', map_clef_error('Authentication error', 401))

        with patch('outlook_web.ai.clef.requests.post') as mock_post:
            mock_post.return_value = self.FakeResponse(200, {
                'success': True,
                'result': {
                    'response': {
                        'model': 'clef',
                        'answers': {'ok': 0.4},
                    },
                },
            })
            nested = call_clef(
                account_id='acc-123',
                api_token='tok',
                model='clef',
                state='ping',
                questions={'ok': {'type': 'noul'}},
            )
        self.assertEqual(nested['answers']['ok'], 0.4)
        self.assertIn('/@cf/cloudflare/clef', mock_post.call_args.args[0])

        with patch('outlook_web.ai.clef.requests.post') as mock_post:
            mock_post.return_value = self.FakeResponse(401, {
                'success': False,
                'errors': [{'code': 10000, 'message': 'Authentication error'}],
            })
            with self.assertRaises(RuntimeError) as raised:
                call_clef(
                    account_id='acc-123',
                    api_token='bad',
                    state='ping',
                    questions={'ok': {'type': 'noul'}},
                )
        self.assertIn('鉴权失败', str(raised.exception))


class AiDraftFlagTests(unittest.TestCase):
    def test_attach_flags_only_when_nonempty_draft_exists(self):
        import sqlite3
        from outlook_web.ai.db import ensure_ai_schema
        from outlook_web.ai.draft_flags import attach_ai_draft_flags_to_email_items

        db = sqlite3.connect(':memory:')
        db.row_factory = sqlite3.Row
        ensure_ai_schema(db)
        cursor = db.execute(
            '''
            INSERT INTO ai_analysis_runs (
                account_email, message_id, context_scope, provider, model,
                input_fingerprint, status, duration_ms, history_count, contact_email, result_json
            ) VALUES ('User@example.com', 'msg-1', 'current', 'deepseek', 'deepseek-chat',
                      'fp', 'succeeded', 10, 0, '', '{}')
            '''
        )
        db.execute(
            'INSERT INTO ai_drafts (run_id, kind, reply_text, reply_text_zh) VALUES (?, ?, ?, ?)',
            (cursor.lastrowid, 'initial', 'Thanks, we will check.', '感谢'),
        )
        empty_run = db.execute(
            '''
            INSERT INTO ai_analysis_runs (
                account_email, message_id, context_scope, provider, model,
                input_fingerprint, status, duration_ms, history_count, contact_email, result_json
            ) VALUES ('user@example.com', 'msg-2', 'current', 'deepseek', 'deepseek-chat',
                      'fp2', 'succeeded', 10, 0, '', '{}')
            '''
        )
        db.execute(
            'INSERT INTO ai_drafts (run_id, kind, reply_text, reply_text_zh) VALUES (?, ?, ?, ?)',
            (empty_run.lastrowid, 'initial', '  ', ''),
        )
        db.commit()

        items = attach_ai_draft_flags_to_email_items(
            db,
            [
                {'id': 'msg-1'},
                {'id': 'msg-2'},
                {'id': 'msg-3'},
            ],
            default_account_email='user@example.com',
        )
        flags = {item['id']: item['has_ai_draft'] for item in items}
        self.assertTrue(flags['msg-1'])
        self.assertFalse(flags['msg-2'])
        self.assertFalse(flags['msg-3'])


if __name__ == '__main__':
    unittest.main()

