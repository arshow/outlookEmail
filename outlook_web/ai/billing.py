"""Capture provider token usage and estimate USD costs at recorded rates."""

import re
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from uuid import uuid4

from outlook_web.ai.constants import PROVIDERS

# USD per million tokens, in thousandths for integer nanodollars per token.
# Order: uncached input, cache read, cache write, output.
_STANDARD = {
    'openai': {
        'gpt-6-luna': (100, 10, 125, 500),
        'gpt-6-sol': (2000, 200, 2500, 10000),
        'gpt-6-astra': (10000, 1000, 12500, 50000),
        'gpt-6.2-sol': (2000, 100, 2500, 10000),
        'gpt-6.2-astra': (8000, 400, 10000, 40000),
        'gpt-5-mini': (250, 25, None, 2000),
        'gpt-5.4-mini': (750, 75, None, 4500),
    },
    'gemini': {
        'gemini-2.5-flash': (300, 30, None, 2500),
        'gemini-4-hydrogen': (1500, 75, None, 7500),
        'gemini-3.8-flash': (750, 75, None, 3750),
    },
    # Peak rates are used for estimates, since the provider's holiday calendar affects invoices.
    'deepseek': {
        'deepseek-flash': (300, 6, None, 1200),
        'deepseek-v4-pro': (1320, 44, None, 3960),
    },
}
_LUNA_FAMILY = {'gpt-6-luna', 'gpt-6-sol', 'gpt-6-astra'}
_RATE_FIELDS = ('input_rate', 'cached_rate', 'cache_write_rate', 'output_rate')
_CUSTOM_RATE_SCALE = 1_000_000  # USD per million tokens to picodollars per token.


def save_model_rates(db, data):
    provider = str(data.get('provider') or '').strip().lower()
    model = str(data.get('model') or '').strip()
    if provider not in PROVIDERS or not model or len(model) > 200:
        raise ValueError('请选择提供商并填写有效模型 ID')
    rates = []
    for field in _RATE_FIELDS:
        try:
            amount = Decimal(str(data.get(field, '')))
            if not amount.is_finite() or not 0 <= amount <= 100_000:
                raise ValueError
            scaled = amount * _CUSTOM_RATE_SCALE
            if scaled != scaled.to_integral_value():
                raise ValueError
            rates.append(int(scaled))
        except (InvalidOperation, ValueError):
            raise ValueError('费率须为 0 至 100000 美元，每百万 Token 最多保留 6 位小数') from None

    with db:
        db.execute('''
            INSERT INTO ai_model_prices VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(provider, model) DO UPDATE SET
                input_rate=excluded.input_rate, cached_rate=excluded.cached_rate,
                cache_write_rate=excluded.cache_write_rate, output_rate=excluded.output_rate
        ''', (provider, model, *rates))
        # Fill gaps only. Keep the cost already recorded at the rate used for that call.
        cost = '''
            SET estimated_cost_nanousd = (
                (input_tokens - cached_tokens - cache_write_tokens) * ? +
                cached_tokens * ? + cache_write_tokens * ? + output_tokens * ? + 500
            ) / 1000
            WHERE model = ? AND estimated_cost_nanousd IS NULL
                AND input_tokens >= cached_tokens + cache_write_tokens
        '''
        db.execute(f'UPDATE ai_model_usage {cost} AND provider = ?', (*rates, model, provider))
        if provider == 'openai':
            db.execute(f'UPDATE ai_openai_usage {cost}', (*rates, model))


def list_model_rates(db):
    rows = db.execute('SELECT * FROM ai_model_prices ORDER BY provider, model').fetchall()
    return [
        {'provider': row['provider'], 'model': row['model'],
         **{field: row[field] / _CUSTOM_RATE_SCALE for field in _RATE_FIELDS}}
        for row in rows
    ]


def _usage_values(provider, model, response):
    usage = response.get('usageMetadata' if provider == 'gemini' else 'usage')
    if not isinstance(usage, dict):
        return None
    response_id = response.get('responseId' if provider == 'gemini' else 'id')
    if not isinstance(response_id, str) or not response_id:
        response_id = uuid4().hex
    if provider == 'gemini':
        model = response.get('modelVersion') or model
        candidates = usage.get('candidatesTokenCount', 0)
        thoughts = usage.get('thoughtsTokenCount', 0)
        if type(candidates) is not int or type(thoughts) is not int or min(candidates, thoughts) < 0:
            return None
        counts = (usage.get('promptTokenCount'), usage.get('cachedContentTokenCount', 0), 0,
                  candidates + thoughts)
    else:
        model = response.get('model') or model
        details = usage.get('input_tokens_details') or {}
        if not isinstance(details, dict):
            return None
        if provider == 'openai':
            counts = (usage.get('input_tokens'), details.get('cached_tokens', 0),
                      details.get('cache_write_tokens', 0), usage.get('output_tokens'))
        else:
            counts = (usage.get('prompt_tokens'), usage.get('prompt_cache_hit_tokens', 0), 0,
                      usage.get('completion_tokens'))
    if not isinstance(model, str) or not model:
        return None
    if any(type(value) is not int or not 0 <= value <= 10_000_000 for value in counts):
        return None
    return response_id, model, counts


def _standard_rates(provider, model, input_tokens, response):
    if provider == 'openai':
        if response.get('service_tier', 'default') != 'default':
            return None
        model = re.sub(r'-\d{4}-\d{2}-\d{2}$', '', model)
    if provider == 'deepseek':
        model = {
            'deepseek-v4.1-flash-1017': 'deepseek-flash',
            'deepseek-v4-pro-0813': 'deepseek-v4-pro',
            'deepseek-v4-flash': 'deepseek-flash',
        }.get(model.lower(), model)
    rates = _STANDARD[provider].get(model)
    if rates is None:
        return None
    if provider == 'openai' and model in _LUNA_FAMILY and input_tokens > 272_000:
        uncached, read, write, output = rates
        return uncached * 2, read * 2, write * 2, output * 3 // 2
    if provider == 'gemini' and model == 'gemini-3.8-flash' and datetime.now(timezone.utc).year >= 2027:
        return tuple(rate * 2 if rate is not None else None for rate in rates)
    return rates


def record_model_usage(db, provider, requested_model, response, official):
    values = _usage_values(provider, requested_model, response)
    if values is None:
        return
    response_id, model, counts = values
    input_tokens, cached, cache_write, output = counts
    custom = db.execute('''
        SELECT input_rate, cached_rate, cache_write_rate, output_rate
        FROM ai_model_prices WHERE provider = ? AND model IN (?, ?)
        ORDER BY model = ? DESC LIMIT 1
    ''', (provider, model, requested_model, model)).fetchone()
    rates = custom if custom is not None else (
        _standard_rates(provider, model, input_tokens, response) if official else None
    )
    cost = None
    if rates is not None and cached + cache_write <= input_tokens:
        billable = (input_tokens - cached - cache_write, cached, cache_write, output)
        if all(rate is not None or tokens == 0 for tokens, rate in zip(billable, rates)):
            cost = sum(tokens * (rate or 0) for tokens, rate in zip(billable, rates))
            if custom is not None:
                cost = (cost + 500) // 1000

    with db:
        db.execute('''
            INSERT INTO ai_model_usage (
                provider, response_id, model, input_tokens, cached_tokens, cache_write_tokens,
                output_tokens, estimated_cost_nanousd
            )
            SELECT ?, ?, ?, ?, ?, ?, ?, ?
            WHERE ? != 'openai' OR NOT EXISTS (
                SELECT 1 FROM ai_openai_usage WHERE response_id = ?
            )
            ON CONFLICT(provider, response_id) DO NOTHING
        ''', (provider, response_id, model, *counts, cost, provider, response_id))


def summarize_model_usage(db):
    rows = db.execute('''
        WITH usage AS (
            SELECT provider, model, input_tokens, cached_tokens, cache_write_tokens,
                   output_tokens, estimated_cost_nanousd
            FROM ai_model_usage WHERE created_at >= datetime('now', '-30 days')
            UNION ALL
            SELECT 'openai', model, input_tokens, cached_tokens, cache_write_tokens,
                   output_tokens, estimated_cost_nanousd
            FROM ai_openai_usage WHERE created_at >= datetime('now', '-30 days')
        )
        SELECT provider, model, COUNT(*) AS requests,
               SUM(input_tokens) AS input_tokens, SUM(cached_tokens) AS cached_tokens,
               SUM(cache_write_tokens) AS cache_write_tokens, SUM(output_tokens) AS output_tokens,
               SUM(estimated_cost_nanousd) AS estimated_cost_nanousd,
               COUNT(*) - COUNT(estimated_cost_nanousd) AS unpriced_requests
        FROM usage GROUP BY provider, model
        ORDER BY requests DESC, provider, model
    ''').fetchall()
    return [dict(row) for row in rows]
