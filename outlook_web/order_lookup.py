"""Look up Shopify orders by buyer email through the configured order API."""

from __future__ import annotations

import json
import re
from typing import Any, Dict, List, Optional
from urllib.parse import urlsplit

import requests

ORDER_LOOKUP_PATH = '/api/open/v1/orders/by-email'
ORDER_LOOKUP_LIMIT = 20
ORDER_LOOKUP_TIMEOUT = 20
_EMAIL_RE = re.compile(r'^[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}$', re.I)


class OrderLookupError(Exception):
    def __init__(self, message: str, status: int = 502):
        super().__init__(message)
        self.status = status


def normalize_lookup_email(value: Any) -> str:
    email = str(value or '').strip().lower()
    if not email or len(email) > 254 or not _EMAIL_RE.match(email):
        raise OrderLookupError('请提供有效邮箱', 400)
    return email


def _as_list(value: Any) -> List[Any]:
    if isinstance(value, list):
        return value
    if isinstance(value, str) and value.strip().startswith('['):
        try:
            parsed = json.loads(value)
        except json.JSONDecodeError:
            return []
        return parsed if isinstance(parsed, list) else []
    return []


def _item_label(item: Any) -> str:
    if not isinstance(item, dict):
        return ''
    name = str(item.get('title') or item.get('name') or item.get('sku') or '').strip()
    if not name:
        return ''
    quantity = item.get('quantity')
    if quantity in (None, '', 1, '1'):
        return name
    return f'{name} × {quantity}'


def summarize_order(order: Dict[str, Any]) -> Dict[str, Any]:
    store = order.get('store') if isinstance(order.get('store'), dict) else {}
    items = [label for label in (_item_label(item) for item in _as_list(order.get('line_items'))) if label]
    created = str(order.get('created_at_bj') or order.get('created_at') or '').strip()
    return {
        'id': order.get('id'),
        'order_number': str(order.get('order_number') or '').strip(),
        'created_at': created,
        'financial_status': str(order.get('financial_status') or '').strip(),
        'fulfillment_status': str(order.get('fulfillment_status') or '').strip(),
        'total_price': str(order.get('total_price') or '').strip(),
        'currency': str(order.get('currency') or '').strip(),
        'full_name': str(order.get('full_name') or '').strip(),
        'tracking_number': str(order.get('tracking_number') or '').strip(),
        'store_name': str(store.get('name') or '').strip(),
        'items': items[:8],
    }


def lookup_orders_by_email(
    *,
    base_url: str,
    api_key: str,
    email: Any,
    cursor: str = '',
    session: Optional[requests.Session] = None,
) -> Dict[str, Any]:
    address = normalize_lookup_email(email)
    root = str(base_url or '').strip().rstrip('/')
    key = str(api_key or '').strip()
    if not root or not key:
        raise OrderLookupError('请先在 AI 回复管理配置订单接口', 400)
    parsed = urlsplit(root)
    if parsed.scheme not in ('http', 'https') or not parsed.hostname:
        raise OrderLookupError('订单接口地址无效', 400)
    page_cursor = str(cursor or '').strip()
    if len(page_cursor) > 200 or any(char.isspace() for char in page_cursor):
        raise OrderLookupError('订单分页参数无效', 400)

    params = {'email': address, 'limit': ORDER_LOOKUP_LIMIT}
    if page_cursor:
        params['cursor'] = page_cursor
    getter = session.get if session is not None else requests.get
    try:
        response = getter(
            f'{root}{ORDER_LOOKUP_PATH}',
            params=params,
            headers={'X-Api-Key': key, 'Accept': 'application/json'},
            timeout=ORDER_LOOKUP_TIMEOUT,
            allow_redirects=False,
        )
    except requests.RequestException as exc:
        raise OrderLookupError('订单接口暂时无法连接') from exc

    if response.status_code in (301, 302, 303, 307, 308):
        raise OrderLookupError('订单接口发生了跳转，已停止请求')
    try:
        payload = response.json()
    except ValueError:
        payload = {}
    if not isinstance(payload, dict):
        payload = {}
    if response.status_code == 401:
        raise OrderLookupError(str(payload.get('message') or '订单接口密钥无效'))
    if response.status_code >= 400 or payload.get('success') is False:
        raise OrderLookupError(str(payload.get('message') or '订单查询失败'))

    orders = [
        summarize_order(item)
        for item in (payload.get('orders') or [])
        if isinstance(item, dict)
    ]
    page = payload.get('page') if isinstance(payload.get('page'), dict) else {}
    next_cursor = str(page.get('next_cursor') or '').strip()
    return {
        'success': True,
        'email': address,
        'orders': orders,
        'page': {
            'has_more': bool(page.get('has_more')) and bool(next_cursor),
            'next_cursor': next_cursor if page.get('has_more') else '',
        },
    }
