"""Bundled official price snapshot and its standard mail-token rates."""

import json
import re
from datetime import date
from decimal import Decimal
from functools import lru_cache
from pathlib import Path


@lru_cache(maxsize=1)
def pricing_catalog():
    path = Path(__file__).with_name('pricing_catalog.json')
    return json.loads(path.read_text(encoding='utf-8'))


def _nanousd(value):
    if value in ('', '-'):
        return None
    return int(Decimal(value.removeprefix('$')) * 1000)


@lru_cache(maxsize=1)
def _openai_standard():
    wide, narrow = pricing_catalog()['providers']['openai']['sections'][0]['tables'][:2]
    by_model = {}
    for model, *prices in wide['rows']:
        # The official wide table orders each group by input, output, cache read, 30m write and 12h write.
        short = tuple(_nanousd(prices[index]) for index in (0, 2, 3, 1))
        long = tuple(_nanousd(prices[index]) for index in (5, 7, 8, 6))
        by_model[model.split(' (', 1)[0]] = short, long
    for model, input_rate, output_rate, read_rate in narrow['rows']:
        rates = (_nanousd(input_rate), _nanousd(read_rate), None, _nanousd(output_rate))
        by_model[model] = rates, rates
    return by_model


# These model classes expose a single paid text rate in the Standard table.
# Models with tiered, per-modality or per-request fees remain visible in the catalogue.
_GEMINI_TEXT_MODELS = {
    'gemini-4-carbon', 'gemini-4-neon', 'gemini-4-hydrogen', 'gemini-4-argon',
    'gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.5-flash-lite',
    'gemini-2.5-flash', 'gemini-2.5-flash-lite',
}


def _display_rate(value):
    if value is None:
        return '—'
    return '$' + format(Decimal(value).scaleb(-3).normalize(), 'f')


@lru_cache(maxsize=3)
def pricing_overview(provider):
    catalog = pricing_catalog()
    sections = catalog['providers'][provider]['sections']
    if provider == 'gemini':
        snapshot_date = date.fromisoformat(catalog['as_of'])
        rows = []
        for index, section in enumerate(sections):
            model = section.get('id')
            rates = standard_token_rates(provider, model, 0, pricing_date=snapshot_date)
            if rates:
                input_rate, cached, _, output = rates
                rows.append((model, '历史费率' if model == 'gemini-2.5-flash' else '标准',
                             _display_rate(input_rate), _display_rate(output), _display_rate(cached), index))
        return rows
    if provider == 'deepseek':
        table = sections[0]['tables'][0]
        rows = []
        for column, model in enumerate(table['headers'][1:], start=1):
            for period, label in (('PEAK', '峰时'), ('OFF-PEAK', '非峰时')):
                prices = {row[0].split(' · ')[1]: row[column] for row in table['rows']
                          if row[0].split(' · ')[-1] == period}
                rows.append((model, label, prices['1M INPUT TOKENS (CACHE MISS)'],
                             prices['1M OUTPUT TOKENS'], prices['1M INPUT TOKENS (CACHE HIT)'], 0))
        return rows
    return []


@lru_cache(maxsize=1)
def _gemini_standard():
    rates = {}
    for section in pricing_catalog()['providers']['gemini']['sections']:
        model = section.get('id')
        if model not in _GEMINI_TEXT_MODELS:
            continue
        standard = next(table for table in section['tables'] if table['label'] == 'Standard')
        prices = {row[0]: row[-1] for row in standard['rows']}
        fields = (
            next(value for name, value in prices.items() if name.startswith('Input price')),
            prices['Context caching price'],
            next(value for name, value in prices.items() if name.startswith('Output price')),
        )
        # The first amount describes text. Only two selected models list a dated rate change.
        amounts = [re.findall(r'\$[0-9]+(?:\.[0-9]+)?', field) for field in fields]
        initial = (_nanousd(amounts[0][0]), _nanousd(amounts[1][0]), None, _nanousd(amounts[2][0]))
        upcoming = None
        if model in ('gemini-3.8-flash', 'gemini-3.6-flash'):
            upcoming = (_nanousd(amounts[0][1]), _nanousd(amounts[1][1]), None, _nanousd(amounts[2][1]))
        rates[model] = initial, upcoming
    return rates


@lru_cache(maxsize=1)
def _deepseek_peak():
    table = pricing_catalog()['providers']['deepseek']['sections'][0]['tables'][0]
    peak = [row for row in table['rows'] if row[0].endswith('· PEAK')]
    return {
        model: (_nanousd(peak[1][column]), _nanousd(peak[0][column]), None, _nanousd(peak[2][column]))
        for column, model in enumerate(table['headers'][1:], start=1)
    }


def standard_token_rates(provider, model, input_tokens, *, pricing_date):
    if provider == 'openai':
        alias = re.sub(r'-\d{4}-\d{2}-\d{2}$', '', model)
        rates = _openai_standard().get(alias)
        return rates[input_tokens > 272_000] if rates else None
    if provider == 'gemini':
        rates = _gemini_standard().get(model)
        if rates:
            initial, upcoming = rates
            return upcoming if upcoming and pricing_date >= date(2027, 1, 1) else initial
    if provider == 'deepseek':
        alias = {
            'deepseek-v4.1-flash-1017': 'deepseek-flash',
            'deepseek-v4-pro-0813': 'deepseek-v4-pro',
            'deepseek-v4-flash': 'deepseek-flash',
            'deepseek-v4-flash-vision-exp': 'deepseek-flash',
        }.get(model.lower(), model)
        return _deepseek_peak().get(alias)
    return None
