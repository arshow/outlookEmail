"""Local OpenAI API usage and estimated token costs."""

import re

_LUNA_MODEL = re.compile(r'gpt-6-luna(?:-\d{4}-\d{2}-\d{2})?')
# Standard USD pricing per million tokens, expressed as nanodollars per token.
# https://developers.openai.com/api/docs/models/gpt-6-luna
_LUNA_STANDARD = (100, 10, 125, 500)
_LUNA_LONG_CONTEXT = (200, 20, 250, 750)


def record_openai_usage(db, response):
    response_id = response.get('id')
    model = response.get('model')
    usage = response.get('usage')
    if not isinstance(response_id, str) or not response_id or not isinstance(model, str) or not model:
        return
    if not isinstance(usage, dict):
        return

    input_tokens = usage.get('input_tokens')
    output_tokens = usage.get('output_tokens')
    details = usage.get('input_tokens_details') or {}
    if not isinstance(details, dict):
        return
    cached = details.get('cached_tokens', 0)
    cache_write = details.get('cache_write_tokens', 0)
    counts = (input_tokens, cached, cache_write, output_tokens)
    if any(type(value) is not int or value < 0 for value in counts):
        return

    cost = None
    if (_LUNA_MODEL.fullmatch(model)
            and response.get('service_tier', 'default') == 'default'
            and cached + cache_write <= input_tokens):
        rates = _LUNA_LONG_CONTEXT if input_tokens > 272_000 else _LUNA_STANDARD
        billable = (input_tokens - cached - cache_write, cached, cache_write, output_tokens)
        cost = sum(tokens * rate for tokens, rate in zip(billable, rates))

    db.execute(
        '''
        INSERT INTO ai_openai_usage (
            response_id, model, input_tokens, cached_tokens, cache_write_tokens,
            output_tokens, estimated_cost_nanousd
        ) VALUES (?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(response_id) DO NOTHING
        ''',
        (response_id, model, *counts, cost),
    )
    db.commit()


def summarize_openai_usage(db):
    rows = db.execute('''
        SELECT model, COUNT(*) AS requests,
               SUM(input_tokens) AS input_tokens, SUM(cached_tokens) AS cached_tokens,
               SUM(cache_write_tokens) AS cache_write_tokens, SUM(output_tokens) AS output_tokens,
               SUM(estimated_cost_nanousd) AS estimated_cost_nanousd,
               COUNT(*) - COUNT(estimated_cost_nanousd) AS unpriced_requests
        FROM ai_openai_usage
        WHERE created_at >= datetime('now', '-30 days')
        GROUP BY model
        ORDER BY requests DESC, model
    ''').fetchall()
    return [dict(row) for row in rows]
