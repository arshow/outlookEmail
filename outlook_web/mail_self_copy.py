"""Identify the inbox copy created when a reply is also sent to the mailbox itself.

Reply and reply-all put the sending account on Cc so the sent reply stays in
the inbox. That copy would otherwise arrive as a normal unread message and be
pushed to Telegram and the other notification channels. A custom header marks
copies this app sends; older copies are recognized when the sender is the
mailbox and the mailbox is still listed in To or Cc.
"""

from __future__ import annotations

import email
from email.policy import default as default_email_policy
from email.utils import getaddresses
from typing import Any, Dict, Iterable, Optional, Set

from outlook_web.mail_reply_address import extract_first_email_address

SELF_COPY_HEADER = 'x-self-copy'
SELF_COPY_HEADER_VALUE = '1'
SELF_COPY_RECEIPT_FOLDERS = {'inbox', 'junkemail'}
_HEADER_TRUTHY = {'1', 'true', 'yes', 'on'}


def collect_addresses(value: Any) -> Set[str]:
    if value is None or value == '':
        return set()
    if isinstance(value, (list, tuple, set)):
        found: Set[str] = set()
        for item in value:
            found |= collect_addresses(item)
        return found
    if isinstance(value, dict):
        found = set()
        nested = value.get('emailAddress')
        if nested is not None:
            found |= collect_addresses(nested)
        for key in ('address', 'email', 'value'):
            if value.get(key):
                found |= collect_addresses(value.get(key))
        return found
    text = str(value).strip()
    if not text:
        return set()
    found = set()
    for _name, address in getaddresses([text]):
        normalized = extract_first_email_address(address)
        if normalized:
            found.add(normalized)
    if not found:
        normalized = extract_first_email_address(text)
        if normalized:
            found.add(normalized)
    return found


def includes_own_address(from_email: Any, to_list: Any = None, cc_list: Any = None,
                         bcc_list: Any = None) -> bool:
    sender = extract_first_email_address(from_email)
    if not sender:
        return False
    recipients: Set[str] = set()
    for value in (to_list, cc_list, bcc_list):
        recipients |= collect_addresses(value)
    return sender in recipients


def graph_internet_message_headers(from_email: Any, to_list: Any = None, cc_list: Any = None,
                                   bcc_list: Any = None) -> list:
    if not includes_own_address(from_email, to_list, cc_list, bcc_list):
        return []
    return [{'name': SELF_COPY_HEADER, 'value': SELF_COPY_HEADER_VALUE}]


def stamp_self_copy_header(message: Any, from_email: Any, to_list: Any = None,
                           cc_list: Any = None, bcc_list: Any = None) -> Any:
    if message is None or not includes_own_address(from_email, to_list, cc_list, bcc_list):
        return message
    if not message.get(SELF_COPY_HEADER):
        message[SELF_COPY_HEADER] = SELF_COPY_HEADER_VALUE
    return message


def header_marks_self_copy(value: Any) -> bool:
    if value is True:
        return True
    if isinstance(value, (list, tuple)):
        return any(header_marks_self_copy(item) for item in value)
    if isinstance(value, dict):
        name = str(value.get('name') or '').strip().lower()
        if name and name != SELF_COPY_HEADER:
            return False
        return header_marks_self_copy(value.get('value'))
    return str(value or '').strip().lower() in _HEADER_TRUTHY


def graph_self_copy_header_value(detail: Any) -> str:
    if not isinstance(detail, dict):
        return ''
    headers = detail.get('internetMessageHeaders') or []
    if not isinstance(headers, list):
        return ''
    for item in headers:
        if not isinstance(item, dict):
            continue
        if str(item.get('name') or '').strip().lower() != SELF_COPY_HEADER:
            continue
        return str(item.get('value') or '').strip()
    return ''


def self_copy_fields_from_raw(raw: Any) -> Dict[str, str]:
    try:
        if isinstance(raw, str):
            parsed = email.message_from_string(raw, policy=default_email_policy)
        elif isinstance(raw, (bytes, bytearray)):
            parsed = email.message_from_bytes(bytes(raw), policy=default_email_policy)
        else:
            return {}
    except Exception:
        return {}
    return {
        'from': str(parsed.get('From') or ''),
        'to': str(parsed.get('To') or ''),
        'cc': str(parsed.get('Cc') or ''),
        'self_copy_header': str(parsed.get(SELF_COPY_HEADER) or ''),
    }


def is_self_copy_receipt_folder(folder: Any) -> bool:
    return str(folder or '').strip().lower() in SELF_COPY_RECEIPT_FOLDERS


def message_is_self_copy(account_email: Any, message: Any) -> bool:
    """True when this message is the mailbox's own outbound copy.

    The sender must be the mailbox. A copied header alone is not enough, so a
    message forged with only the header still has to arrive from this account.
    """
    if not isinstance(message, dict):
        return False
    account = extract_first_email_address(account_email)
    if not account:
        return False
    sender = extract_first_email_address(message.get('from') or message.get('sender') or '')
    if sender != account:
        return False
    if header_marks_self_copy(message.get('self_copy_header')):
        return True
    if header_marks_self_copy(message.get('internetMessageHeaders')):
        return True
    recipients: Set[str] = set()
    for key in ('to', 'cc', 'recipients'):
        recipients |= collect_addresses(message.get(key))
    return account in recipients


def coerce_stored_self_copy(value: Any) -> bool:
    if isinstance(value, str):
        return value.strip().lower() in _HEADER_TRUTHY
    return value is True or value == 1


def annotate_self_copy_items(account_email: Any, items: Optional[Iterable[Any]],
                             default_folder: str = '',
                             prefer_default_folder: bool = False) -> None:
    for item in items or []:
        if not isinstance(item, dict):
            continue
        if prefer_default_folder and str(default_folder or '').strip():
            folder = str(default_folder).strip().lower()
        else:
            folder = str(item.get('folder') or default_folder or '').strip().lower()
        if folder.startswith('graph:') or folder.startswith('imap:'):
            folder = ''
        receipt = is_self_copy_receipt_folder(folder)
        detected = receipt and message_is_self_copy(account_email, item)
        stored = receipt and coerce_stored_self_copy(item.get('is_self_copy'))
        item['is_self_copy'] = bool(detected or stored)


def retained_self_copy_value(account_email: Any, item: Any, folder: Any) -> int:
    if not isinstance(item, dict) or not is_self_copy_receipt_folder(folder):
        return 0
    if message_is_self_copy(account_email, item) or coerce_stored_self_copy(item.get('is_self_copy')):
        return 1
    return 0
