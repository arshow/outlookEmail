from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed, wait
import secrets
import threading
import time
from typing import TYPE_CHECKING, Any, Dict, List, Optional
from flask import copy_current_request_context
from outlook_web.mail_fetch_progress import (
    begin_mail_fetch_progress, get_mail_fetch_progress,
    start_async_mail_fetch, get_async_mail_fetch_result,
)
from outlook_web.mail_self_copy import (
    annotate_self_copy_items,
    graph_self_copy_header_value,
    is_self_copy_receipt_folder,
    retained_self_copy_value,
)


def manual_mail_fetch_async(handler):
    @wraps(handler)
    def dispatch(*args, **kwargs):
        if request.args.get('async') != '1' or is_local_retention_request():
            return handler(*args, **kwargs)
        request_id = request.args.get('progress_id', '')

        @copy_current_request_context
        def run():
            response = app.make_response(handler(*args, **kwargs))
            payload = response.get_json(silent=True)
            return payload if isinstance(payload, dict) else {
                'success': False, 'error': {'code': 'MAIL_RESPONSE_INVALID', 'message': '邮件任务返回异常，请重试', 'status': response.status_code}
            }

        try:
            start_async_mail_fetch(request_id, run)
        except (ValueError, RuntimeError) as exc:
            return jsonify({'success': False, 'error': str(exc)}), 400 if isinstance(exc, ValueError) else 429
        return jsonify({'success': True, 'pending': True, 'request_id': request_id}), 202
    return dispatch

from outlook_web.mail_identity import (
    choose_retained_mail_winner,
    normalize_internet_message_id,
    retained_mail_identity_key,
    sender_email_from_header,
)
from outlook_web.mail_contact_history import (
    CONTACT_HISTORY_DEFAULT_LIMIT,
    CONTACT_HISTORY_MAX_LIMIT,
    fetch_local_contact_history,
)
from outlook_web.mail_notes import (
    EMAIL_NOTE_MAX_LENGTH,
    attach_notes_to_email_items,
    normalize_email_note_folder,
    normalize_email_note_id_mode,
    normalize_email_note_message_id,
    resolve_contact_email_for_item,
    save_contact_note,
    save_email_note,
)
from outlook_web.mail_reply_address import attach_preferred_reply_address, extract_first_email_address
from outlook_web.shopify_order import extract_shopify_order_details, is_shopify_order

if TYPE_CHECKING:
    # These segmented files are executed into the shared `web_outlook_app`
    # globals at runtime. Importing from the assembled module keeps IDE
    # inspections from flagging the shared names as unresolved.
    from web_outlook_app import *  # noqa: F403


TOKEN_REFRESH_SCOPE_KEY = 'all_outlook'
VALID_ACCOUNT_REFRESH_STATUSES = {'success', 'failed', 'never'}
VALID_REFRESH_STATUS_FILTERS = {'all', 'success', 'failed', 'never'}
TOKEN_REFRESH_CONFLICT_MESSAGE = '已有 Token 全量刷新任务在执行，请稍后再试'
TOKEN_REFRESH_STOP_REQUESTED_MESSAGE = '已请求停止，当前账号处理完成后会结束任务'
TOKEN_REFRESH_STOPPED_MESSAGE = '已手动停止全量刷新任务'
SELECTED_REFRESH_TASK_TTL_SECONDS = 300
LOG_PAGINATION_DEFAULT_LIMIT = 100
LOG_PAGINATION_MAX_LIMIT = 1000
token_refresh_stop_event = threading.Event()
selected_refresh_tasks: Dict[str, Dict[str, Any]] = {}
selected_refresh_tasks_lock = threading.Lock()


def normalize_account_refresh_status_value(status: Any) -> str:
    normalized = str(status or '').strip().lower()
    if normalized in VALID_ACCOUNT_REFRESH_STATUSES:
        return normalized
    return 'never'


def normalize_refresh_status_filter(status: Any) -> str:
    normalized = str(status or '').strip().lower()
    if normalized in VALID_REFRESH_STATUS_FILTERS:
        return normalized
    return 'all'


def get_account_field(account: Any, field_name: str, default: Any) -> Any:
    if account is None:
        return default
    if isinstance(account, dict):
        return account.get(field_name, default)
    try:
        return account[field_name]
    except (KeyError, IndexError, TypeError, AttributeError):
        return default


def parse_log_pagination(limit_value: Any = None, offset_value: Any = 0,
                         default_limit: int = LOG_PAGINATION_DEFAULT_LIMIT,
                         max_limit: int = LOG_PAGINATION_MAX_LIMIT) -> tuple[int, int]:
    try:
        limit = int(limit_value) if limit_value not in (None, '') else default_limit
    except (TypeError, ValueError):
        limit = default_limit
    try:
        offset = int(offset_value or 0)
    except (TypeError, ValueError):
        offset = 0
    return max(1, min(limit, max_limit)), max(0, offset)


def escape_sql_like_literal(value: Any, escape_char: str = '\\') -> str:
    text = str(value or '')
    return (
        text
        .replace(escape_char, escape_char + escape_char)
        .replace('%', escape_char + '%')
        .replace('_', escape_char + '_')
    )


def is_outlook_refreshable_account(account: Any) -> bool:
    if account is None:
        return False
    account_type = str(get_account_field(account, 'account_type', 'outlook') or 'outlook').strip().lower()
    status = str(get_account_field(account, 'status', 'active') or 'active').strip().lower()
    return account_type == 'outlook' and status == 'active'


def ensure_token_refresh_state_row(db_conn=None) -> None:
    db = db_conn or get_db()
    db.execute(
        '''
        INSERT OR IGNORE INTO token_refresh_state (
            scope_key, trigger_type, status, total_count, success_count, failed_count, updated_at
        )
        VALUES (?, ?, ?, 0, 0, 0, CURRENT_TIMESTAMP)
        ''',
        (TOKEN_REFRESH_SCOPE_KEY, '', 'idle')
    )


def get_token_refresh_snapshot(db_conn=None) -> Dict[str, Any]:
    db = db_conn or get_db()
    ensure_token_refresh_state_row(db)
    row = db.execute(
        '''
        SELECT *
        FROM token_refresh_state
        WHERE scope_key = ?
        LIMIT 1
        ''',
        (TOKEN_REFRESH_SCOPE_KEY,)
    ).fetchone()
    return dict(row) if row else {}


def mark_token_refresh_snapshot_running(trigger_type: str, total_count: int, db_conn=None) -> None:
    db = db_conn or get_db()
    ensure_token_refresh_state_row(db)
    db.execute(
        '''
        UPDATE token_refresh_state
        SET trigger_type = ?,
            status = 'running',
            started_at = CURRENT_TIMESTAMP,
            finished_at = NULL,
            total_count = ?,
            success_count = 0,
            failed_count = 0,
            error_summary = NULL,
            updated_at = CURRENT_TIMESTAMP
        WHERE scope_key = ?
        ''',
        (trigger_type, max(0, int(total_count or 0)), TOKEN_REFRESH_SCOPE_KEY)
    )


def mark_token_refresh_snapshot_finished(trigger_type: str, total_count: int,
                                         success_count: int, failed_count: int,
                                         error_summary: str = '', db_conn=None,
                                         status_override: Optional[str] = None) -> None:
    db = db_conn or get_db()
    ensure_token_refresh_state_row(db)
    normalized_total = max(0, int(total_count or 0))
    normalized_success = max(0, int(success_count or 0))
    normalized_failed = max(0, int(failed_count or 0))
    if status_override in {'idle', 'success', 'partial_failed', 'failed'}:
        final_status = status_override
    elif normalized_total <= 0:
        final_status = 'idle'
    elif normalized_failed <= 0:
        final_status = 'success'
    elif normalized_success > 0:
        final_status = 'partial_failed'
    else:
        final_status = 'failed'

    db.execute(
        '''
        UPDATE token_refresh_state
        SET trigger_type = ?,
            status = ?,
            finished_at = CURRENT_TIMESTAMP,
            total_count = ?,
            success_count = ?,
            failed_count = ?,
            error_summary = ?,
            updated_at = CURRENT_TIMESTAMP
        WHERE scope_key = ?
        ''',
        (
            trigger_type,
            final_status,
            normalized_total,
            normalized_success,
            normalized_failed,
            sanitize_error_details(error_summary)[:500] if error_summary else None,
            TOKEN_REFRESH_SCOPE_KEY,
        )
    )


def query_refreshable_accounts(db_conn=None, account_ids: Optional[List[int]] = None,
                               search: str = '', refresh_status: str = 'all',
                               page: int = 1, page_size: int = 100) -> Dict[str, Any]:
    db = db_conn or get_db()
    refresh_status = normalize_refresh_status_filter(refresh_status)
    page = max(1, int(page or 1))
    page_size = max(1, min(10000, int(page_size or 100)))
    offset = (page - 1) * page_size

    where_clauses = [
        "COALESCE(a.account_type, 'outlook') = 'outlook'",
        "a.status = 'active'",
    ]
    params: List[Any] = []

    normalized_search = str(search or '').strip()
    if normalized_search:
        where_clauses.append(
            "(a.email LIKE ? ESCAPE '\\' OR COALESCE(a.remark, '') LIKE ? ESCAPE '\\' OR COALESCE(g.name, '') LIKE ? ESCAPE '\\')"
        )
        like_value = f'%{escape_sql_like_literal(normalized_search)}%'
        params.extend([like_value, like_value, like_value])


    if refresh_status != 'all':
        where_clauses.append("COALESCE(NULLIF(a.last_refresh_status, ''), 'never') = ?")
        params.append(refresh_status)

    if account_ids is not None:
        normalized_ids = []
        seen_ids = set()
        for account_id in account_ids:
            try:
                normalized_id = int(account_id)
            except (TypeError, ValueError):
                continue
            if normalized_id <= 0 or normalized_id in seen_ids:
                continue
            seen_ids.add(normalized_id)
            normalized_ids.append(normalized_id)
        if not normalized_ids:
            return {'items': [], 'total': 0, 'page': page, 'page_size': page_size}
        where_clauses.append(f"a.id IN ({','.join('?' * len(normalized_ids))})")
        params.extend(normalized_ids)

    where_sql = ' AND '.join(where_clauses)
    total_row = db.execute(
        f'''
        SELECT COUNT(*) AS total_count
        FROM accounts a
        LEFT JOIN groups g ON a.group_id = g.id
        WHERE {where_sql}
        ''',
        tuple(params)
    ).fetchone()
    total_count = total_row['total_count'] if total_row else 0

    rows = db.execute(
        f'''
        SELECT a.*, g.name AS group_name, g.color AS group_color
        FROM accounts a
        LEFT JOIN groups g ON a.group_id = g.id
        WHERE {where_sql}
        ORDER BY
            CASE COALESCE(NULLIF(a.last_refresh_status, ''), 'never')
                WHEN 'failed' THEN 0
                WHEN 'never' THEN 1
                ELSE 2
            END,
            CASE WHEN a.last_refresh_at IS NULL OR a.last_refresh_at = '' THEN 1 ELSE 0 END,
            a.last_refresh_at DESC,
            a.created_at DESC,
            a.id DESC
        LIMIT ? OFFSET ?
        ''',
        tuple([*params, page_size, offset])
    ).fetchall()

    accounts = [resolve_account_record(row) for row in rows]
    tags_by_account = get_account_tags_map([account['id'] for account in accounts], db)
    items = []
    for account in accounts:
        account['tags'] = tags_by_account.get(account['id'], [])
        items.append(serialize_account_summary(account))

    return {
        'items': items,
        'total': total_count,
        'page': page,
        'page_size': page_size,
    }


def build_refresh_stats(db_conn=None) -> Dict[str, Any]:
    db = db_conn or get_db()
    ensure_token_refresh_state_row(db)
    snapshot = get_token_refresh_snapshot(db)

    counts_row = db.execute(
        '''
        SELECT
            COUNT(*) AS total_count,
            SUM(CASE WHEN COALESCE(NULLIF(last_refresh_status, ''), 'never') = 'success' THEN 1 ELSE 0 END) AS success_count,
            SUM(CASE WHEN COALESCE(NULLIF(last_refresh_status, ''), 'never') = 'failed' THEN 1 ELSE 0 END) AS failed_count,
            SUM(CASE WHEN COALESCE(NULLIF(last_refresh_status, ''), 'never') = 'never' THEN 1 ELSE 0 END) AS never_count
        FROM accounts
        WHERE status = 'active'
          AND COALESCE(account_type, 'outlook') = 'outlook'
        '''
    ).fetchone()

    total_count = counts_row['total_count'] if counts_row and counts_row['total_count'] is not None else 0
    success_count = counts_row['success_count'] if counts_row and counts_row['success_count'] is not None else 0
    failed_count = counts_row['failed_count'] if counts_row and counts_row['failed_count'] is not None else 0
    never_count = counts_row['never_count'] if counts_row and counts_row['never_count'] is not None else 0

    snapshot_status = str(snapshot.get('status') or '').strip().lower()
    last_refresh_time = snapshot.get('finished_at')
    if not last_refresh_time:
        row = db.execute(
            '''
            SELECT MAX(created_at) AS last_refresh_time
            FROM account_refresh_logs
            WHERE refresh_type IN ('manual', 'scheduled')
            '''
        ).fetchone()
        last_refresh_time = row['last_refresh_time'] if row else None

    if snapshot_status not in {'running', 'success', 'partial_failed', 'failed'}:
        if total_count <= 0 or never_count == total_count:
            snapshot_status = 'idle'
        elif failed_count <= 0:
            snapshot_status = 'success'
        elif success_count > 0:
            snapshot_status = 'partial_failed'
        else:
            snapshot_status = 'failed'

    return {
        'total': total_count,
        'success_count': success_count,
        'failed_count': failed_count,
        'never_count': never_count,
        'last_refresh_time': last_refresh_time,
        'last_refresh_status': snapshot_status,
        'running': snapshot_status == 'running',
        'trigger_type': snapshot.get('trigger_type') or '',
        'error_summary': snapshot.get('error_summary') or '',
    }


class TokenRefreshInProgressError(RuntimeError):
    """当前已有全量刷新任务执行中。"""


def cleanup_refresh_logs(db_conn=None) -> int:
    db = db_conn or get_db()
    should_commit = db_conn is None
    try:
        cursor = db.execute(
            "DELETE FROM account_refresh_logs WHERE created_at < datetime('now', '-6 months')"
        )
        if should_commit:
            db.commit()
        return max(0, int(cursor.rowcount or 0))
    except Exception:
        if should_commit:
            try:
                db.rollback()
            except Exception:
                pass
        raise


def clear_token_refresh_stop_request() -> None:
    token_refresh_stop_event.clear()


def request_token_refresh_stop() -> None:
    token_refresh_stop_event.set()


def is_token_refresh_stop_requested() -> bool:
    return token_refresh_stop_event.is_set()


def acquire_token_refresh_run_lock() -> None:
    if not token_refresh_run_lock.acquire(blocking=False):
        raise TokenRefreshInProgressError(TOKEN_REFRESH_CONFLICT_MESSAGE)


def release_token_refresh_run_lock(acquired: bool) -> None:
    if not acquired:
        return
    try:
        token_refresh_run_lock.release()
    except RuntimeError:
        pass


def build_refresh_error_summary(failed_list: List[Dict[str, Any]], fallback_message: str = '') -> str:
    parts = [
        f"{item.get('email') or 'unknown'}: {item.get('error') or '未知错误'}"
        for item in failed_list[:5]
    ]
    if not parts and fallback_message:
        parts.append(sanitize_error_details(fallback_message))
    return '; '.join(parts)


def finalize_stopped_full_refresh(conn, snapshot_trigger_type: str, total: int,
                                  success_count: int, failed_count: int,
                                  failed_list: List[Dict[str, Any]],
                                  delay_seconds: int = 0) -> Dict[str, Any]:
    processed_count = max(0, success_count + failed_count)
    if total <= 0:
        final_status = 'idle'
    elif processed_count <= 0:
        final_status = 'failed'
    elif processed_count < total:
        final_status = 'partial_failed' if success_count > 0 else 'failed'
    elif failed_count <= 0:
        final_status = 'success'
    elif success_count > 0:
        final_status = 'partial_failed'
    else:
        final_status = 'failed'

    error_summary = build_refresh_error_summary(failed_list, TOKEN_REFRESH_STOPPED_MESSAGE)
    mark_token_refresh_snapshot_finished(
        snapshot_trigger_type,
        total,
        success_count,
        failed_count,
        error_summary,
        conn,
        status_override=final_status
    )
    conn.commit()

    return build_stopped_refresh_payload(
        total,
        success_count,
        failed_count,
        failed_list,
        delay_seconds=delay_seconds,
        refresh_type=snapshot_trigger_type,
    )


def build_stopped_refresh_payload(total: int, success_count: int, failed_count: int,
                                  failed_list: List[Dict[str, Any]],
                                  delay_seconds: int = 0,
                                  refresh_type: str = '') -> Dict[str, Any]:
    processed_count = max(0, success_count + failed_count)
    return {
        'type': 'stopped',
        'message': TOKEN_REFRESH_STOPPED_MESSAGE,
        'total': total,
        'processed_count': processed_count,
        'success_count': success_count,
        'failed_count': failed_count,
        'failed_list': failed_list,
        'delay_seconds': max(0, int(delay_seconds or 0)),
        'refresh_type': refresh_type,
    }


def wait_refresh_delay(delay_seconds: int) -> bool:
    import time as time_module

    remaining = max(0.0, float(delay_seconds or 0))
    while remaining > 0:
        if is_token_refresh_stop_requested():
            return False
        sleep_seconds = min(0.25, remaining)
        time_module.sleep(sleep_seconds)
        remaining -= sleep_seconds
    return not is_token_refresh_stop_requested()


def finalize_aborted_full_refresh(conn, snapshot_trigger_type: str, log_refresh_type: str,
                                  total: int, success_count: int, failed_count: int,
                                  failed_list: List[Dict[str, Any]], current_account=None,
                                  current_account_counted: bool = False,
                                  error: Exception | None = None) -> Dict[str, Any]:
    failure_message = sanitize_error_details(str(error or '未知错误')) or '未知错误'
    active_total = max(0, int(total or 0))

    if current_account is not None and not current_account_counted:
        failed_count += 1
        failed_item = {
            'id': current_account['id'],
            'email': current_account['email'],
            'error': failure_message,
        }
        failed_list.append(failed_item)
        try:
            log_refresh_result(
                current_account['id'],
                current_account['email'],
                log_refresh_type,
                'failed',
                failure_message,
                db_conn=conn
            )
            conn.commit()
        except Exception as log_error:
            try:
                conn.rollback()
            except Exception:
                pass
            print(f"记录异常刷新结果失败: {str(log_error)}")
        if active_total <= 0:
            active_total = success_count + failed_count

    final_status = 'partial_failed' if success_count > 0 else 'failed'
    error_summary = build_refresh_error_summary(failed_list, failure_message)
    mark_token_refresh_snapshot_finished(
        snapshot_trigger_type,
        active_total,
        success_count,
        failed_count,
        error_summary,
        conn,
        status_override=final_status
    )
    conn.commit()

    return {
        'type': 'error',
        'message': failure_message,
        'total': active_total,
        'success_count': success_count,
        'failed_count': failed_count,
        'failed_list': failed_list,
        'refresh_type': snapshot_trigger_type,
    }


def finalize_aborted_retry_refresh(conn, log_refresh_type: str,
                                   total: int, success_count: int, failed_count: int,
                                   failed_list: List[Dict[str, Any]], current_account=None,
                                   current_account_counted: bool = False,
                                   error: Exception | None = None) -> Dict[str, Any]:
    failure_message = sanitize_error_details(str(error or '未知错误')) or '未知错误'
    active_total = max(0, int(total or 0))

    if current_account is not None and not current_account_counted:
        failed_count += 1
        failed_item = {
            'id': current_account['id'],
            'email': current_account['email'],
            'error': failure_message,
        }
        failed_list.append(failed_item)
        try:
            log_refresh_result(
                current_account['id'],
                current_account['email'],
                log_refresh_type,
                'failed',
                failure_message,
                db_conn=conn
            )
            conn.commit()
        except Exception as log_error:
            try:
                conn.rollback()
            except Exception:
                pass
            print(f"记录异常重试结果失败: {str(log_error)}")
        if active_total <= 0:
            active_total = success_count + failed_count

    return {
        'type': 'error',
        'message': failure_message,
        'total': active_total,
        'success_count': success_count,
        'failed_count': failed_count,
        'failed_list': failed_list,
        'refresh_type': 'retry_failed',
    }


def log_refresh_result(account_id: int, account_email: str, refresh_type: str, status: str,
                       error_message: str = None, db_conn=None):
    """记录刷新结果到数据库"""
    db = db_conn or get_db()
    should_commit = db_conn is None
    normalized_status = 'success' if str(status or '').strip().lower() == 'success' else 'failed'
    sanitized_error = sanitize_error_details(error_message)[:500] if error_message else None
    try:
        db.execute('''
            INSERT INTO account_refresh_logs (account_id, account_email, refresh_type, status, error_message)
            VALUES (?, ?, ?, ?, ?)
        ''', (account_id, account_email, refresh_type, normalized_status, sanitized_error))

        db.execute(
            '''
            UPDATE accounts
            SET last_refresh_at = CURRENT_TIMESTAMP,
                last_refresh_status = ?,
                last_refresh_error = ?,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            ''',
            (
                normalized_status,
                sanitized_error if normalized_status == 'failed' else None,
                account_id,
            )
        )

        if should_commit:
            db.commit()
        return True
    except Exception as e:
        if should_commit:
            try:
                db.rollback()
            except Exception:
                pass
        print(f"记录刷新结果失败: {str(e)}")
        return False


def persist_rotated_refresh_token(account_id: int, refresh_token: str, db_conn=None) -> bool:
    """保存微软返回的新 refresh_token。"""
    token_value = str(refresh_token or '').strip()
    if not token_value:
        return False

    db = db_conn or get_db()
    should_commit = db_conn is None
    try:
        db.execute(
            '''
            UPDATE accounts
            SET refresh_token = ?, refresh_token_updated_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            ''',
            (encrypt_data(token_value), account_id)
        )
        if should_commit:
            db.commit()
        return True
    except Exception as e:
        if should_commit:
            try:
                db.rollback()
            except Exception:
                pass
        print(f"保存轮换 refresh_token 失败: {str(e)}")
        return False


def extract_token_response_error(response, fallback: str = '未知错误') -> str:
    try:
        error_data = response.json()
    except Exception:
        return str(getattr(response, 'text', '') or getattr(response, 'reason', '') or fallback)
    return str(error_data.get('error_description', error_data.get('error', fallback)) or fallback)


def log_forwarding_result(account_id: int, account_email: str, message_id: str, channel: str,
                          status: str, error_message: str = None, db_conn=None):
    """记录转发结果到数据库"""
    db = db_conn or get_db()
    should_commit = db_conn is None
    try:
        db.execute('''
            INSERT INTO forwarding_logs (account_id, account_email, message_id, channel, status, error_message)
            VALUES (?, ?, ?, ?, ?, ?)
        ''', (
            account_id,
            account_email,
            str(message_id or ''),
            channel,
            status,
            sanitize_error_details(error_message)[:500] if error_message else None,
        ))
        if should_commit:
            db.commit()
        return True
    except Exception as e:
        if should_commit:
            try:
                db.rollback()
            except Exception:
                pass
        print(f"记录转发结果失败: {str(e)}")
        return False


def test_refresh_token(client_id: str, refresh_token: str, proxy_url: str = None,
                       fallback_proxy_urls: List[str] = None,
                       authorization_type: str = '') -> tuple:
    """测试 refresh token，返回 (成功, 错误, 新 token, 实际通道)。"""
    preferred = normalize_outlook_authorization_type(authorization_type)
    channel_order = ('imap', 'graph') if preferred == 'imap' else ('graph', 'imap')
    errors = []

    for channel in channel_order:
        if channel == 'graph':
            try:
                response = request_graph_token_response(
                    client_id,
                    refresh_token,
                    proxy_url=proxy_url,
                    fallback_proxy_urls=fallback_proxy_urls,
                    include_original_scope_fallback=True,
                )
            except Exception as exc:
                errors.append(f'Graph 刷新请求异常: {str(exc)}')
                continue
            if response.status_code == 200:
                try:
                    payload = response.json()
                except Exception:
                    payload = {}
                return True, None, str(payload.get('refresh_token') or '').strip(), 'graph'
            errors.append(f'Graph 刷新失败: {extract_token_response_error(response)}')
            continue

        try:
            response = request_imap_token_response(
                client_id,
                refresh_token,
                proxy_url=proxy_url,
                fallback_proxy_urls=fallback_proxy_urls,
            )
        except Exception as exc:
            errors.append(f'IMAP 刷新请求异常: {str(exc)}')
            continue
        if response.status_code == 200:
            try:
                payload = response.json()
            except Exception:
                payload = {}
            return True, None, str(payload.get('refresh_token') or '').strip(), 'imap'
        errors.append(f'IMAP 刷新失败: {extract_token_response_error(response)}')

    return False, '; '.join(errors) or 'Graph/IMAP 刷新失败', '', ''


def refresh_outlook_account_token(account: sqlite3.Row, refresh_type: str = 'manual',
                                  db_conn=None) -> Dict[str, Any]:
    """刷新单个 Outlook 账号的 refresh token 并记录结果。"""
    account_id = account['id']
    account_email = account['email']
    client_id = account['client_id']
    encrypted_refresh_token = account['refresh_token']

    # 与邮件拉取一致：账号 override → 分组继承 → {mail} 展开
    # 定时刷新可能无 Flask app context，必须把 db_conn 传给代理解析
    proxy_config = get_account_resolved_proxy_config(dict(account), db=db_conn)
    proxy_url = proxy_config.get('proxy_url', '') or ''
    fallback_proxy_urls = [
        proxy_config.get('fallback_proxy_url_1', '') or '',
        proxy_config.get('fallback_proxy_url_2', '') or '',
    ]
    log_outbound_proxy_usage(
        f'Token刷新 {account_email}',
        proxy_url or '',
        label='primary',
    )
    for index, fallback in enumerate(fallback_proxy_urls, start=1):
        if str(fallback or '').strip():
            log_outbound_proxy_usage(
                f'Token刷新 {account_email}',
                fallback,
                label=f'fallback{index}',
            )

    # 解密 refresh_token
    try:
        refresh_token = decrypt_data(encrypted_refresh_token) if encrypted_refresh_token else encrypted_refresh_token
    except Exception as e:
        error_msg = sanitize_error_details(f"解密 token 失败: {str(e)}")
        log_refresh_result(account_id, account_email, refresh_type, 'failed', error_msg, db_conn=db_conn)
        return {
            'success': False,
            'error_message': error_msg,
            'error_payload': build_error_payload(
                "TOKEN_DECRYPT_FAILED",
                "Token 解密失败",
                "DecryptionError",
                500,
                error_msg
            )
        }

    refresh_result = test_refresh_token(
        client_id,
        refresh_token,
        proxy_url,
        fallback_proxy_urls,
        authorization_type=get_account_authorization_type(account),
    )
    try:
        success, error_msg, rotated_refresh_token, actual_channel = refresh_result
    except (TypeError, ValueError):
        success, error_msg, rotated_refresh_token = refresh_result
        actual_channel = ''
    actual_channel = normalize_outlook_authorization_type(actual_channel)
    sanitized_error = sanitize_error_details(error_msg) if error_msg else ''

    if success and rotated_refresh_token and rotated_refresh_token != refresh_token:
        persist_rotated_refresh_token(account_id, rotated_refresh_token, db_conn)
    if success and actual_channel:
        try:
            update_account_authorization_type(account_id, actual_channel, db=db_conn)
        except Exception:
            pass

    # 记录刷新结果
    log_refresh_result(
        account_id,
        account_email,
        refresh_type,
        'success' if success else 'failed',
        sanitized_error or None,
        db_conn=db_conn
    )

    if success:
        return {
            'success': True,
            'message': 'Token 刷新成功',
            'authorization_type': actual_channel,
        }

    return {
        'success': False,
        'error_message': sanitized_error or '未知错误',
        'authorization_type': actual_channel,
        'error_payload': build_error_payload(
            "TOKEN_REFRESH_FAILED",
            "Token 刷新失败",
            "RefreshTokenError",
            400,
            sanitized_error or "未知错误"
        )
    }


@app.route('/api/accounts/<int:account_id>/refresh', methods=['POST'])
@login_required
def api_refresh_account(account_id):
    """刷新单个账号的 token"""
    db = get_db()
    cursor = db.execute(
        'SELECT id, email, client_id, refresh_token, group_id, account_type, provider, authorization_type, '
        'proxy_url, fallback_proxy_url_1, fallback_proxy_url_2 '
        'FROM accounts WHERE id = ?',
        (account_id,),
    )
    account = cursor.fetchone()

    if not account:
        error_payload = build_error_payload(
            "ACCOUNT_NOT_FOUND",
            "账号不存在",
            "NotFoundError",
            404,
            f"account_id={account_id}"
        )
        return jsonify({'success': False, 'error': error_payload})

    if (account['account_type'] or '').strip().lower() == 'imap':
        return jsonify({'success': False, 'error': 'IMAP 账号无需刷新 Token'})

    cleanup_refresh_logs()
    result = refresh_outlook_account_token(account, 'manual')
    if result['success']:
        return jsonify({'success': True, 'message': result['message']})
    return jsonify({'success': False, 'error': result['error_payload']})


@app.route('/api/accounts/refresh-selected', methods=['POST'])
@login_required
def api_refresh_selected_accounts():
    """刷新选中账号的 token。"""
    data = request.get_json(silent=True) or {}
    raw_account_ids = data.get('account_ids') or []

    if not isinstance(raw_account_ids, list):
        return jsonify({'success': False, 'error': '账号列表格式错误'})

    account_ids = []
    seen_ids = set()
    for account_id in raw_account_ids:
        try:
            normalized_id = int(account_id)
        except (TypeError, ValueError):
            continue
        if normalized_id <= 0 or normalized_id in seen_ids:
            continue
        seen_ids.add(normalized_id)
        account_ids.append(normalized_id)

    if not account_ids:
        return jsonify({'success': False, 'error': '请选择要刷新的账号'})

    cleanup_refresh_logs()
    db = get_db()
    placeholders = ','.join('?' * len(account_ids))
    cursor = db.execute(f'''
        SELECT id, email, client_id, refresh_token, group_id, account_type, provider, authorization_type,
               proxy_url, fallback_proxy_url_1, fallback_proxy_url_2
        FROM accounts
        WHERE id IN ({placeholders})
        ORDER BY email COLLATE NOCASE ASC
    ''', account_ids)
    accounts = cursor.fetchall()

    found_ids = {row['id'] for row in accounts}
    success_count = 0
    failed_count = 0
    skipped_count = 0
    failed_list = []
    skipped_list = []

    missing_ids = [account_id for account_id in account_ids if account_id not in found_ids]
    for missing_id in missing_ids:
        skipped_count += 1
        skipped_list.append({
            'id': missing_id,
            'email': f'账号 #{missing_id}',
            'reason': '账号不存在或已删除'
        })

    for account in accounts:
        if (account['account_type'] or '').strip().lower() == 'imap':
            skipped_count += 1
            skipped_list.append({
                'id': account['id'],
                'email': account['email'],
                'reason': 'IMAP 账号无需刷新 Token'
            })
            continue

        result = refresh_outlook_account_token(account, 'manual')
        if result['success']:
            success_count += 1
            continue

        failed_count += 1
        failed_list.append({
            'id': account['id'],
            'email': account['email'],
            'error': result.get('error_message') or '未知错误'
        })

    requested_count = len(account_ids)
    processed_count = success_count + failed_count
    message_parts = [f'成功 {success_count}']
    if failed_count:
        message_parts.append(f'失败 {failed_count}')
    if skipped_count:
        message_parts.append(f'跳过 {skipped_count}')

    return jsonify({
        'success': True,
        'message': f'已处理 {requested_count} 个账号，' + '，'.join(message_parts),
        'requested_count': requested_count,
        'processed_count': processed_count,
        'success_count': success_count,
        'failed_count': failed_count,
        'skipped_count': skipped_count,
        'failed_list': failed_list,
        'skipped_list': skipped_list,
    })


def load_active_outlook_accounts_for_refresh(db_conn) -> List[sqlite3.Row]:
    cursor = db_conn.execute(
        '''
        SELECT id, email, client_id, refresh_token, group_id, status, account_type, provider, authorization_type,
               proxy_url, fallback_proxy_url_1, fallback_proxy_url_2
        FROM accounts
        WHERE status = 'active'
          AND COALESCE(account_type, 'outlook') = 'outlook'
        ORDER BY email COLLATE NOCASE ASC
        '''
    )
    return cursor.fetchall()


def load_selected_outlook_accounts_for_refresh(db_conn, account_ids: List[int]) -> List[sqlite3.Row]:
    if not account_ids:
        return []

    placeholders = ','.join('?' * len(account_ids))
    rows = db_conn.execute(
        f'''
        SELECT id, email, client_id, refresh_token, group_id, status, account_type, provider, authorization_type,
               proxy_url, fallback_proxy_url_1, fallback_proxy_url_2
        FROM accounts
        WHERE id IN ({placeholders})
        ''',
        tuple(account_ids)
    ).fetchall()
    order_map = {account_id: index for index, account_id in enumerate(account_ids)}
    return sorted(
        [row for row in rows if is_outlook_refreshable_account(row)],
        key=lambda row: order_map.get(row['id'], len(order_map)),
    )


def load_failed_outlook_accounts_for_refresh(db_conn) -> List[sqlite3.Row]:
    cursor = db_conn.execute(
        '''
        SELECT id, email, client_id, refresh_token, group_id, status, account_type, provider, authorization_type,
               proxy_url, fallback_proxy_url_1, fallback_proxy_url_2
        FROM accounts
        WHERE status = 'active'
          AND COALESCE(account_type, 'outlook') = 'outlook'
          AND COALESCE(NULLIF(last_refresh_status, ''), 'never') = 'failed'
        ORDER BY last_refresh_at DESC, id DESC
        '''
    )
    return cursor.fetchall()


def get_refresh_delay_seconds(db_conn) -> int:
    row = db_conn.execute(
        "SELECT value FROM settings WHERE key = 'refresh_delay_seconds'"
    ).fetchone()
    try:
        return max(0, min(60, int(row['value']) if row and row['value'] is not None else 5))
    except (TypeError, ValueError):
        return 5


def run_full_refresh(snapshot_trigger_type: str, log_refresh_type: str,
                     progress_callback=None, db_conn=None) -> Dict[str, Any]:
    lock_acquired = False
    owns_connection = db_conn is None
    conn = db_conn or sqlite3.connect(DATABASE)
    conn.execute('PRAGMA foreign_keys = ON')
    conn.row_factory = sqlite3.Row
    accounts: List[sqlite3.Row] = []
    delay_seconds = 0
    total = 0
    success_count = 0
    failed_count = 0
    failed_list: List[Dict[str, Any]] = []
    current_account = None
    current_account_counted = False

    try:
        acquire_token_refresh_run_lock()
        lock_acquired = True
        clear_token_refresh_stop_request()
        cleanup_refresh_logs(conn)
        conn.commit()

        accounts = load_active_outlook_accounts_for_refresh(conn)
        delay_seconds = get_refresh_delay_seconds(conn)
        total = len(accounts)

        mark_token_refresh_snapshot_running(snapshot_trigger_type, total, conn)
        conn.commit()

        if progress_callback:
            progress_callback({
                'type': 'start',
                'total': total,
                'delay_seconds': delay_seconds,
                'refresh_type': snapshot_trigger_type,
            })

        for index, account in enumerate(accounts, 1):
            if is_token_refresh_stop_requested():
                stopped_payload = finalize_stopped_full_refresh(
                    conn,
                    snapshot_trigger_type,
                    total,
                    success_count,
                    failed_count,
                    failed_list,
                    delay_seconds
                )
                if progress_callback:
                    progress_callback(stopped_payload)
                return stopped_payload

            current_account = account
            current_account_counted = False
            if progress_callback:
                progress_callback({
                    'type': 'progress',
                    'current': index,
                    'total': total,
                    'account_id': account['id'],
                    'email': account['email'],
                    'success_count': success_count,
                    'failed_count': failed_count,
                })

            result = refresh_outlook_account_token(account, log_refresh_type, db_conn=conn)
            conn.commit()

            if result.get('success'):
                success_count += 1
            else:
                failed_count += 1
                failed_list.append({
                    'id': account['id'],
                    'email': account['email'],
                    'error': result.get('error_message') or '未知错误',
                })
            current_account_counted = True
            if progress_callback:
                progress_callback({
                    'type': 'account_result',
                    'current': index,
                    'total': total,
                    'account_id': account['id'],
                    'email': account['email'],
                    'status': 'success' if result.get('success') else 'failed',
                    'error_message': result.get('error_message') or '',
                    'success_count': success_count,
                    'failed_count': failed_count,
                })
            if is_token_refresh_stop_requested():
                stopped_payload = finalize_stopped_full_refresh(
                    conn,
                    snapshot_trigger_type,
                    total,
                    success_count,
                    failed_count,
                    failed_list,
                    delay_seconds
                )
                if progress_callback:
                    progress_callback(stopped_payload)
                return stopped_payload

            current_account = None

            if index < total and delay_seconds > 0:
                if progress_callback:
                    progress_callback({'type': 'delay', 'seconds': delay_seconds})
                if not wait_refresh_delay(delay_seconds):
                    stopped_payload = finalize_stopped_full_refresh(
                        conn,
                        snapshot_trigger_type,
                        total,
                        success_count,
                        failed_count,
                        failed_list,
                        delay_seconds
                    )
                    if progress_callback:
                        progress_callback(stopped_payload)
                    return stopped_payload

        error_summary = build_refresh_error_summary(failed_list)
        mark_token_refresh_snapshot_finished(
            snapshot_trigger_type,
            total,
            success_count,
            failed_count,
            error_summary,
            conn
        )
        conn.commit()

        result_payload = {
            'type': 'complete',
            'total': total,
            'success_count': success_count,
            'failed_count': failed_count,
            'failed_list': failed_list,
            'delay_seconds': delay_seconds,
            'refresh_type': snapshot_trigger_type,
        }
        if progress_callback:
            progress_callback(result_payload)
        return result_payload
    except TokenRefreshInProgressError:
        raise
    except Exception as exc:
        error_payload = finalize_aborted_full_refresh(
            conn,
            snapshot_trigger_type,
            log_refresh_type,
            total,
            success_count,
            failed_count,
            failed_list,
            current_account=current_account,
            current_account_counted=current_account_counted,
            error=exc
        )
        if progress_callback:
            progress_callback(error_payload)
        raise
    finally:
        if owns_connection:
            conn.close()
        clear_token_refresh_stop_request()
        release_token_refresh_run_lock(lock_acquired)


def stream_full_refresh_events(snapshot_trigger_type: str, log_refresh_type: str):
    import json

    conn = None
    lock_acquired = False
    accounts: List[sqlite3.Row] = []
    delay_seconds = 0
    total = 0
    success_count = 0
    failed_count = 0
    failed_list: List[Dict[str, Any]] = []
    current_account = None
    current_account_counted = False

    try:
        acquire_token_refresh_run_lock()
        lock_acquired = True
        clear_token_refresh_stop_request()
        conn = sqlite3.connect(DATABASE)
        conn.execute('PRAGMA foreign_keys = ON')
        conn.row_factory = sqlite3.Row

        cleanup_refresh_logs(conn)
        conn.commit()

        accounts = load_active_outlook_accounts_for_refresh(conn)
        delay_seconds = get_refresh_delay_seconds(conn)
        total = len(accounts)

        mark_token_refresh_snapshot_running(snapshot_trigger_type, total, conn)
        conn.commit()
        yield f"data: {json.dumps({'type': 'start', 'total': total, 'delay_seconds': delay_seconds, 'refresh_type': snapshot_trigger_type})}\n\n"

        for index, account in enumerate(accounts, 1):
            if is_token_refresh_stop_requested():
                stopped_payload = finalize_stopped_full_refresh(
                    conn,
                    snapshot_trigger_type,
                    total,
                    success_count,
                    failed_count,
                    failed_list,
                    delay_seconds
                )
                yield f"data: {json.dumps(stopped_payload)}\n\n"
                return

            current_account = account
            current_account_counted = False
            yield f"data: {json.dumps({'type': 'progress', 'current': index, 'total': total, 'account_id': account['id'], 'email': account['email'], 'success_count': success_count, 'failed_count': failed_count})}\n\n"

            result = refresh_outlook_account_token(account, log_refresh_type, db_conn=conn)
            conn.commit()

            if result.get('success'):
                success_count += 1
            else:
                failed_count += 1
                failed_list.append({
                    'id': account['id'],
                    'email': account['email'],
                    'error': result.get('error_message') or '未知错误',
                })
            current_account_counted = True
            yield f"data: {json.dumps({'type': 'account_result', 'current': index, 'total': total, 'account_id': account['id'], 'email': account['email'], 'status': 'success' if result.get('success') else 'failed', 'error_message': result.get('error_message') or '', 'success_count': success_count, 'failed_count': failed_count})}\n\n"
            if is_token_refresh_stop_requested():
                stopped_payload = finalize_stopped_full_refresh(
                    conn,
                    snapshot_trigger_type,
                    total,
                    success_count,
                    failed_count,
                    failed_list,
                    delay_seconds
                )
                yield f"data: {json.dumps(stopped_payload)}\n\n"
                return

            current_account = None

            if index < total and delay_seconds > 0:
                yield f"data: {json.dumps({'type': 'delay', 'seconds': delay_seconds})}\n\n"
                if not wait_refresh_delay(delay_seconds):
                    stopped_payload = finalize_stopped_full_refresh(
                        conn,
                        snapshot_trigger_type,
                        total,
                        success_count,
                        failed_count,
                        failed_list,
                        delay_seconds
                    )
                    yield f"data: {json.dumps(stopped_payload)}\n\n"
                    return

        error_summary = build_refresh_error_summary(failed_list)
        mark_token_refresh_snapshot_finished(
            snapshot_trigger_type,
            total,
            success_count,
            failed_count,
            error_summary,
            conn
        )
        conn.commit()
        yield f"data: {json.dumps({'type': 'complete', 'total': total, 'success_count': success_count, 'failed_count': failed_count, 'failed_list': failed_list, 'delay_seconds': delay_seconds, 'refresh_type': snapshot_trigger_type})}\n\n"
    except TokenRefreshInProgressError as exc:
        yield f"data: {json.dumps({'type': 'conflict', 'message': str(exc), 'refresh_type': snapshot_trigger_type})}\n\n"
    except Exception as exc:
        if conn is not None:
            error_payload = finalize_aborted_full_refresh(
                conn,
                snapshot_trigger_type,
                log_refresh_type,
                total,
                success_count,
                failed_count,
                failed_list,
                current_account=current_account,
                current_account_counted=current_account_counted,
                error=exc
            )
            yield f"data: {json.dumps(error_payload)}\n\n"
        else:
            failure_message = sanitize_error_details(str(exc)) or '未知错误'
            yield f"data: {json.dumps({'type': 'error', 'message': failure_message, 'refresh_type': snapshot_trigger_type})}\n\n"
    finally:
        if conn is not None:
            conn.close()
        clear_token_refresh_stop_request()
        release_token_refresh_run_lock(lock_acquired)


def stream_failed_refresh_events():
    import json

    conn = None
    lock_acquired = False
    accounts: List[sqlite3.Row] = []
    delay_seconds = 0
    total = 0
    success_count = 0
    failed_count = 0
    failed_list: List[Dict[str, Any]] = []
    current_account = None
    current_account_counted = False

    try:
        acquire_token_refresh_run_lock()
        lock_acquired = True
        clear_token_refresh_stop_request()
        conn = sqlite3.connect(DATABASE)
        conn.execute('PRAGMA foreign_keys = ON')
        conn.row_factory = sqlite3.Row

        cleanup_refresh_logs(conn)
        conn.commit()

        accounts = load_failed_outlook_accounts_for_refresh(conn)
        delay_seconds = get_refresh_delay_seconds(conn)
        total = len(accounts)

        yield f"data: {json.dumps({'type': 'start', 'total': total, 'delay_seconds': delay_seconds, 'refresh_type': 'retry_failed'})}\n\n"

        for index, account in enumerate(accounts, 1):
            if is_token_refresh_stop_requested():
                yield f"data: {json.dumps(build_stopped_refresh_payload(total, success_count, failed_count, failed_list, delay_seconds=delay_seconds, refresh_type='retry_failed'))}\n\n"
                return

            current_account = account
            current_account_counted = False
            yield f"data: {json.dumps({'type': 'progress', 'current': index, 'total': total, 'account_id': account['id'], 'email': account['email'], 'success_count': success_count, 'failed_count': failed_count})}\n\n"

            result = refresh_outlook_account_token(account, 'retry', db_conn=conn)
            conn.commit()

            if result.get('success'):
                success_count += 1
            else:
                failed_count += 1
                failed_list.append({
                    'id': account['id'],
                    'email': account['email'],
                    'error': result.get('error_message') or '未知错误',
                })
            current_account_counted = True

            yield f"data: {json.dumps({'type': 'account_result', 'current': index, 'total': total, 'account_id': account['id'], 'email': account['email'], 'status': 'success' if result.get('success') else 'failed', 'error_message': result.get('error_message') or '', 'success_count': success_count, 'failed_count': failed_count})}\n\n"

            if is_token_refresh_stop_requested():
                yield f"data: {json.dumps(build_stopped_refresh_payload(total, success_count, failed_count, failed_list, delay_seconds=delay_seconds, refresh_type='retry_failed'))}\n\n"
                return

            current_account = None

            if index < total and delay_seconds > 0:
                yield f"data: {json.dumps({'type': 'delay', 'seconds': delay_seconds, 'refresh_type': 'retry_failed'})}\n\n"
                if not wait_refresh_delay(delay_seconds):
                    yield f"data: {json.dumps(build_stopped_refresh_payload(total, success_count, failed_count, failed_list, delay_seconds=delay_seconds, refresh_type='retry_failed'))}\n\n"
                    return

        yield f"data: {json.dumps({'type': 'complete', 'total': total, 'success_count': success_count, 'failed_count': failed_count, 'failed_list': failed_list, 'delay_seconds': delay_seconds, 'refresh_type': 'retry_failed'})}\n\n"
    except TokenRefreshInProgressError as exc:
        yield f"data: {json.dumps({'type': 'conflict', 'message': str(exc), 'refresh_type': 'retry_failed'})}\n\n"
    except Exception as exc:
        if conn is not None:
            error_payload = finalize_aborted_retry_refresh(
                conn,
                'retry',
                total,
                success_count,
                failed_count,
                failed_list,
                current_account=current_account,
                current_account_counted=current_account_counted,
                error=exc
            )
            yield f"data: {json.dumps(error_payload)}\n\n"
        else:
            failure_message = sanitize_error_details(str(exc)) or '未知错误'
            yield f"data: {json.dumps({'type': 'error', 'message': failure_message, 'refresh_type': 'retry_failed'})}\n\n"
    finally:
        if conn is not None:
            conn.close()
        clear_token_refresh_stop_request()
        release_token_refresh_run_lock(lock_acquired)


def normalize_refresh_account_ids(raw_account_ids: Any) -> List[int]:
    if isinstance(raw_account_ids, str):
        candidates = raw_account_ids.replace('\n', ',').split(',')
    elif isinstance(raw_account_ids, list):
        candidates = raw_account_ids
    else:
        candidates = []

    account_ids = []
    seen_ids = set()
    for account_id in candidates:
        try:
            normalized_id = int(account_id)
        except (TypeError, ValueError):
            continue
        if normalized_id <= 0 or normalized_id in seen_ids:
            continue
        seen_ids.add(normalized_id)
        account_ids.append(normalized_id)
    return account_ids


def prune_expired_selected_refresh_tasks(now: float) -> None:
    expired_before = now - SELECTED_REFRESH_TASK_TTL_SECONDS
    expired_task_ids = [
        task_id
        for task_id, task in selected_refresh_tasks.items()
        if float(task.get('created_at') or 0) < expired_before
    ]
    for task_id in expired_task_ids:
        selected_refresh_tasks.pop(task_id, None)


def create_selected_refresh_task(account_ids: List[int]) -> str:
    now = time.time()
    with selected_refresh_tasks_lock:
        prune_expired_selected_refresh_tasks(now)
        while True:
            task_id = secrets.token_urlsafe(24)
            if task_id not in selected_refresh_tasks:
                break
        selected_refresh_tasks[task_id] = {
            'account_ids': list(account_ids),
            'created_at': now,
        }
    return task_id


def pop_selected_refresh_task(task_id: str) -> Optional[List[int]]:
    normalized_task_id = str(task_id or '').strip()
    if not normalized_task_id:
        return None

    now = time.time()
    with selected_refresh_tasks_lock:
        prune_expired_selected_refresh_tasks(now)
        task = selected_refresh_tasks.pop(normalized_task_id, None)

    if not task:
        return None
    return normalize_refresh_account_ids(task.get('account_ids') or [])


def stream_selected_refresh_task_events(task_id: str):
    import json

    account_ids = pop_selected_refresh_task(task_id)
    if account_ids is None:
        payload = {
            'type': 'error',
            'message': '刷新任务不存在或已过期',
            'refresh_type': 'manual_selected',
        }
        yield f"data: {json.dumps(payload)}\n\n"
        return

    yield from stream_selected_refresh_events(account_ids)


def stream_selected_refresh_events(account_ids: List[int]):
    import json

    conn = None
    lock_acquired = False
    accounts: List[sqlite3.Row] = []
    delay_seconds = 0
    total = 0
    success_count = 0
    failed_count = 0
    failed_list: List[Dict[str, Any]] = []
    current_account = None
    current_account_counted = False

    if not account_ids:
        yield f"data: {json.dumps({'type': 'error', 'message': '请选择要刷新的账号', 'refresh_type': 'manual_selected'})}\n\n"
        return

    try:
        acquire_token_refresh_run_lock()
        lock_acquired = True
        clear_token_refresh_stop_request()
        conn = sqlite3.connect(DATABASE)
        conn.execute('PRAGMA foreign_keys = ON')
        conn.row_factory = sqlite3.Row

        cleanup_refresh_logs(conn)
        conn.commit()

        accounts = load_selected_outlook_accounts_for_refresh(conn, account_ids)
        delay_seconds = get_refresh_delay_seconds(conn)
        total = len(accounts)

        yield f"data: {json.dumps({'type': 'start', 'total': total, 'delay_seconds': delay_seconds, 'refresh_type': 'manual_selected'})}\n\n"

        for index, account in enumerate(accounts, 1):
            if is_token_refresh_stop_requested():
                yield f"data: {json.dumps(build_stopped_refresh_payload(total, success_count, failed_count, failed_list, delay_seconds=delay_seconds, refresh_type='manual_selected'))}\n\n"
                return

            current_account = account
            current_account_counted = False
            yield f"data: {json.dumps({'type': 'progress', 'current': index, 'total': total, 'account_id': account['id'], 'email': account['email'], 'success_count': success_count, 'failed_count': failed_count})}\n\n"

            result = refresh_outlook_account_token(account, 'manual_selected', db_conn=conn)
            conn.commit()

            if result.get('success'):
                success_count += 1
            else:
                failed_count += 1
                failed_list.append({
                    'id': account['id'],
                    'email': account['email'],
                    'error': result.get('error_message') or '未知错误',
                })
            current_account_counted = True

            yield f"data: {json.dumps({'type': 'account_result', 'current': index, 'total': total, 'account_id': account['id'], 'email': account['email'], 'status': 'success' if result.get('success') else 'failed', 'error_message': result.get('error_message') or '', 'success_count': success_count, 'failed_count': failed_count})}\n\n"

            if is_token_refresh_stop_requested():
                yield f"data: {json.dumps(build_stopped_refresh_payload(total, success_count, failed_count, failed_list, delay_seconds=delay_seconds, refresh_type='manual_selected'))}\n\n"
                return

            current_account = None

            if index < total and delay_seconds > 0:
                yield f"data: {json.dumps({'type': 'delay', 'seconds': delay_seconds, 'refresh_type': 'manual_selected'})}\n\n"
                if not wait_refresh_delay(delay_seconds):
                    yield f"data: {json.dumps(build_stopped_refresh_payload(total, success_count, failed_count, failed_list, delay_seconds=delay_seconds, refresh_type='manual_selected'))}\n\n"
                    return

        yield f"data: {json.dumps({'type': 'complete', 'total': total, 'success_count': success_count, 'failed_count': failed_count, 'failed_list': failed_list, 'delay_seconds': delay_seconds, 'refresh_type': 'manual_selected'})}\n\n"
    except TokenRefreshInProgressError as exc:
        yield f"data: {json.dumps({'type': 'conflict', 'message': str(exc), 'refresh_type': 'manual_selected'})}\n\n"
    except Exception as exc:
        failure_message = sanitize_error_details(str(exc)) or '未知错误'
        if conn is not None and current_account is not None and not current_account_counted:
            failed_count += 1
            failed_list.append({
                'id': current_account['id'],
                'email': current_account['email'],
                'error': failure_message,
            })
            try:
                log_refresh_result(
                    current_account['id'],
                    current_account['email'],
                    'manual_selected',
                    'failed',
                    failure_message,
                    db_conn=conn
                )
                conn.commit()
            except Exception as log_error:
                try:
                    conn.rollback()
                except Exception:
                    pass
                print(f"记录异常批量刷新结果失败: {str(log_error)}")
        yield f"data: {json.dumps({'type': 'error', 'message': failure_message, 'total': total, 'success_count': success_count, 'failed_count': failed_count, 'failed_list': failed_list, 'refresh_type': 'manual_selected'})}\n\n"
    finally:
        if conn is not None:
            conn.close()
        clear_token_refresh_stop_request()
        release_token_refresh_run_lock(lock_acquired)


@app.route('/api/accounts/refresh-all', methods=['GET'])
@login_required
def api_refresh_all_accounts():
    """刷新所有账号的 token（流式响应，实时返回进度）"""
    return Response(stream_full_refresh_events('manual_all', 'manual'), mimetype='text/event-stream')


@app.route('/api/accounts/<int:account_id>/retry-refresh', methods=['POST'])
@login_required
def api_retry_refresh_account(account_id):
    """重试单个失败账号的刷新"""
    return api_refresh_account(account_id)


@app.route('/api/accounts/refresh-failed-stream', methods=['GET'])
@login_required
def api_refresh_failed_accounts_stream():
    """流式重试所有失败账号"""
    return Response(stream_failed_refresh_events(), mimetype='text/event-stream')


@app.route('/api/accounts/refresh-selected-stream', methods=['POST'])
@login_required
def api_create_refresh_selected_accounts_stream_task():
    """初始化选中账号流式刷新任务。"""
    data = request.get_json(silent=True) or {}
    account_ids = normalize_refresh_account_ids(data.get('account_ids') or [])
    if not account_ids:
        return jsonify({'success': False, 'error': '请选择要刷新的账号'})

    task_id = create_selected_refresh_task(account_ids)
    return jsonify({
        'success': True,
        'task_id': task_id,
        'stream_url': f'/api/accounts/refresh-selected-stream/{task_id}',
    })


@app.route('/api/accounts/refresh-selected-stream/<task_id>', methods=['GET'])
@login_required
def api_refresh_selected_accounts_task_stream(task_id):
    """订阅选中账号流式刷新任务。"""
    return Response(stream_selected_refresh_task_events(task_id), mimetype='text/event-stream')


@app.route('/api/accounts/refresh-selected-stream', methods=['GET'])
@login_required
def api_refresh_selected_accounts_stream():
    """选中账号流式刷新需先通过 POST 初始化任务。"""
    return Response(stream_selected_refresh_task_events(''), mimetype='text/event-stream')


@app.route('/api/accounts/refresh-failed', methods=['POST'])
@login_required
def api_refresh_failed_accounts():
    """重试所有失败的账号"""
    cleanup_refresh_logs()
    db = get_db()
    accounts = load_failed_outlook_accounts_for_refresh(db)

    success_count = 0
    failed_count = 0
    failed_list = []

    for account in accounts:
        result = refresh_outlook_account_token(account, 'retry')
        if result['success']:
            success_count += 1
        else:
            failed_count += 1
            failed_list.append({
                'id': account['id'],
                'email': account['email'],
                'error': result.get('error_message') or '未知错误'
            })

    return jsonify({
        'success': True,
        'total': len(accounts),
        'success_count': success_count,
        'failed_count': failed_count,
        'failed_list': failed_list
    })


@app.route('/api/accounts/trigger-scheduled-refresh', methods=['GET'])
@login_required
def api_trigger_scheduled_refresh():
    """手动触发定时刷新（支持强制刷新）"""
    import json
    from datetime import datetime, timedelta

    force = request.args.get('force', 'false').lower() == 'true'

    # 获取配置
    refresh_interval_days = int(get_setting('refresh_interval_days', '30'))

    last_refresh = build_refresh_stats(get_db()).get('last_refresh_time')

    # 判断是否需要刷新（force=true 时跳过检查）
    if not force and last_refresh:
        last_refresh_time = datetime.fromisoformat(last_refresh)
        next_refresh_time = last_refresh_time + timedelta(days=refresh_interval_days)
        if datetime.now() < next_refresh_time:
            return jsonify({
                'success': False,
                'message': f'距离上次刷新未满 {refresh_interval_days} 天，下次刷新时间：{next_refresh_time.strftime("%Y-%m-%d %H:%M:%S")}',
                'last_refresh': last_refresh,
                'next_refresh': next_refresh_time.isoformat()
            })

    # 执行刷新（使用流式响应）
    snapshot_type = 'manual_all' if force else 'scheduled'
    log_type = 'manual' if force else 'scheduled'
    return Response(stream_full_refresh_events(snapshot_type, log_type), mimetype='text/event-stream')


@app.route('/api/accounts/stop-full-refresh', methods=['POST'])
@login_required
def api_stop_full_refresh():
    """请求停止当前全量刷新任务。"""
    if not token_refresh_run_lock.locked():
        clear_token_refresh_stop_request()
        return jsonify({
            'success': False,
            'message': '当前没有进行中的全量刷新任务'
        }), 409

    request_token_refresh_stop()
    return jsonify({
        'success': True,
        'message': TOKEN_REFRESH_STOP_REQUESTED_MESSAGE,
    })



def serialize_refresh_log_row(row):
    account_email = row['current_account_email'] or row['log_account_email']
    return {
        'id': row['id'],
        'account_id': row['account_id'],
        'account_email': account_email,
        'refresh_type': row['refresh_type'],
        'status': row['status'],
        'error_message': row['error_message'],
        'created_at': row['created_at']
    }


@app.route('/api/accounts/refresh-logs', methods=['GET'])
@login_required
def api_get_refresh_logs():
    """获取所有账号的刷新历史（只返回全量刷新：manual 和 scheduled，近半年）"""
    db = get_db()
    limit, offset = parse_log_pagination(
        request.args.get('limit'),
        request.args.get('offset'),
    )

    cursor = db.execute('''
        SELECT
            l.id,
            l.account_id,
            l.account_email AS log_account_email,
            a.email AS current_account_email,
            l.refresh_type,
            l.status,
            l.error_message,
            l.created_at
        FROM account_refresh_logs l
        LEFT JOIN accounts a ON l.account_id = a.id
        WHERE l.refresh_type IN ('manual', 'scheduled')
        AND l.created_at >= datetime('now', '-6 months')
        ORDER BY l.created_at DESC
        LIMIT ? OFFSET ?
    ''', (limit, offset))

    logs = []
    for row in cursor.fetchall():
        logs.append(serialize_refresh_log_row(row))

    return jsonify({'success': True, 'logs': logs})


@app.route('/api/accounts/<int:account_id>/refresh-logs', methods=['GET'])
@login_required
def api_get_account_refresh_logs(account_id):
    """获取单个账号的刷新历史"""
    db = get_db()
    limit, offset = parse_log_pagination(
        request.args.get('limit'),
        request.args.get('offset'),
        default_limit=50,
    )

    cursor = db.execute('''
        SELECT
            l.id,
            l.account_id,
            l.account_email AS log_account_email,
            a.email AS current_account_email,
            l.refresh_type,
            l.status,
            l.error_message,
            l.created_at
        FROM account_refresh_logs l
        LEFT JOIN accounts a ON l.account_id = a.id
        WHERE l.account_id = ?
        ORDER BY l.created_at DESC
        LIMIT ? OFFSET ?
    ''', (account_id, limit, offset))

    logs = []
    for row in cursor.fetchall():
        logs.append(serialize_refresh_log_row(row))

    return jsonify({'success': True, 'logs': logs})


@app.route('/api/accounts/refresh-logs/failed', methods=['GET'])
@login_required
def api_get_failed_refresh_logs():
    """获取所有失败的刷新记录"""
    db = get_db()

    cursor = db.execute('''
        SELECT
            a.id AS account_id,
            a.email AS account_email,
            a.status AS account_status,
            a.last_refresh_status AS status,
            a.last_refresh_error AS error_message,
            a.last_refresh_at AS created_at
        FROM accounts a
        WHERE a.status = 'active'
          AND COALESCE(a.account_type, 'outlook') = 'outlook'
          AND COALESCE(NULLIF(a.last_refresh_status, ''), 'never') = 'failed'
        ORDER BY a.last_refresh_at DESC, a.id DESC
    ''')

    logs = []
    for row in cursor.fetchall():
        logs.append({
            'id': row['account_id'],
            'account_id': row['account_id'],
            'account_email': row['account_email'],
            'account_status': row['account_status'],
            'refresh_type': 'latest',
            'status': row['status'] or 'failed',
            'error_message': row['error_message'],
            'created_at': row['created_at']
        })

    return jsonify({'success': True, 'logs': logs})


@app.route('/api/accounts/forwarding-logs', methods=['GET'])
@login_required
def api_get_forwarding_logs():
    """获取最近的转发记录"""
    db = get_db()
    limit, offset = parse_log_pagination(
        request.args.get('limit'),
        request.args.get('offset'),
    )

    cursor = db.execute('''
        SELECT * FROM forwarding_logs
        WHERE created_at >= datetime('now', '-6 months')
        ORDER BY created_at DESC
        LIMIT ? OFFSET ?
    ''', (limit, offset))

    logs = []
    for row in cursor.fetchall():
        logs.append({
            'id': row['id'],
            'account_id': row['account_id'],
            'account_email': row['account_email'],
            'message_id': row['message_id'],
            'channel': row['channel'],
            'status': row['status'],
            'error_message': row['error_message'],
            'created_at': row['created_at']
        })

    return jsonify({'success': True, 'logs': logs})


@app.route('/api/accounts/forwarding-logs/failed', methods=['GET'])
@login_required
def api_get_failed_forwarding_logs():
    """获取最近失败的转发记录"""
    db = get_db()
    limit, offset = parse_log_pagination(
        request.args.get('limit'),
        request.args.get('offset'),
    )

    cursor = db.execute('''
        SELECT * FROM forwarding_logs
        WHERE status = 'failed'
        AND created_at >= datetime('now', '-6 months')
        ORDER BY created_at DESC
        LIMIT ? OFFSET ?
    ''', (limit, offset))

    logs = []
    for row in cursor.fetchall():
        logs.append({
            'id': row['id'],
            'account_id': row['account_id'],
            'account_email': row['account_email'],
            'message_id': row['message_id'],
            'channel': row['channel'],
            'status': row['status'],
            'error_message': row['error_message'],
            'created_at': row['created_at']
        })

    return jsonify({'success': True, 'logs': logs})


@app.route('/api/accounts/<int:account_id>/forwarding-logs', methods=['GET'])
@login_required
def api_get_account_forwarding_logs(account_id):
    """获取单个账号的转发记录"""
    db = get_db()
    account = get_account_by_id(account_id)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'}), 404
    limit, offset = parse_log_pagination(
        request.args.get('limit'),
        request.args.get('offset'),
    )
    failed_only = str(request.args.get('failed_only', '')).strip().lower() in ('1', 'true', 'yes', 'on')

    query = '''
        SELECT * FROM forwarding_logs
        WHERE account_id = ?
        AND created_at >= datetime('now', '-6 months')
    '''
    params = [account_id]
    if failed_only:
        query += " AND status = 'failed'"
    query += '''
        ORDER BY created_at DESC
        LIMIT ? OFFSET ?
    '''
    params.extend([limit, offset])

    cursor = db.execute(query, tuple(params))

    logs = []
    for row in cursor.fetchall():
        logs.append({
            'id': row['id'],
            'account_id': row['account_id'],
            'account_email': row['account_email'],
            'message_id': row['message_id'],
            'channel': row['channel'],
            'status': row['status'],
            'error_message': row['error_message'],
            'created_at': row['created_at']
        })

    return jsonify({
        'success': True,
        'logs': logs,
        'account': {
            'id': account['id'],
            'email': account.get('email', ''),
            'status': account.get('status', 'active'),
            'forward_enabled': bool(account.get('forward_enabled')),
            'forward_last_checked_at': account.get('forward_last_checked_at', ''),
        }
    })


@app.route('/api/accounts/refresh-stats', methods=['GET'])
@login_required
def api_get_refresh_stats():
    """获取刷新统计信息（统计当前失败状态的邮箱数量）"""
    return jsonify({'success': True, 'stats': build_refresh_stats()})


@app.route('/api/accounts/refresh-status-list', methods=['GET'])
@login_required
def api_get_refresh_status_list():
    """获取 Token 刷新管理所需的账号状态列表。"""
    q = request.args.get('q', '')
    status = request.args.get('status', 'all')
    page = request.args.get('page', 1, type=int)
    page_size = request.args.get('page_size', 100, type=int)

    payload = query_refreshable_accounts(
        get_db(),
        search=q,
        refresh_status=status,
        page=page,
        page_size=page_size,
    )
    payload['stats'] = build_refresh_stats(get_db())
    return jsonify({'success': True, **payload})


# ==================== 邮件 API ====================



# ==================== Email Deletion Helpers ====================

_GRAPH_DELETE_REAUTH_MARKERS = (
    'authorization_requestdenied',
    'erroraccessdenied',
    'access is denied',
    'insufficient privileges',
    'authorization has been denied',
    'mail.readwrite',
)


def is_graph_delete_reauthorization_error(status_code: Any, error_body: Any) -> bool:
    """删除失败是否因为缺少写权限或授权失效。"""
    try:
        code = int(status_code or 0)
    except (TypeError, ValueError):
        code = 0
    if code in {401, 403}:
        return True
    try:
        details_text = json.dumps(error_body, ensure_ascii=True).lower()
    except Exception:
        details_text = str(error_body or '').lower()
    return any(marker in details_text for marker in _GRAPH_DELETE_REAUTH_MARKERS)


def graph_delete_error_text(status_code: Any, error_body: Any) -> str:
    if isinstance(error_body, str):
        details = error_body.strip()
    else:
        try:
            details = json.dumps(error_body, ensure_ascii=False)
        except Exception:
            details = str(error_body or '')
    details = sanitize_error_details(details)[:300]
    if is_graph_delete_reauthorization_error(status_code, error_body):
        message = '删除邮件失败：账号缺少邮件写权限（Mail.ReadWrite）或授权已失效，请对该账号重新授权后重试'
        return f'{message}（{details}）' if details else message
    if details:
        return f'删除邮件失败：{details}'
    return f'删除邮件失败（Status: {status_code}）'


def delete_emails_graph(client_id: str, refresh_token: str, message_ids: List[str], proxy_url: str = None,
                        fallback_proxy_urls: List[str] = None) -> Dict[str, Any]:
    """通过 Graph API 批量删除邮件（永久删除）"""
    access_token = get_access_token_graph(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return {
            "success": False,
            "success_count": 0,
            "failed_count": len(message_ids or []),
            "deleted_ids": [],
            "updated_ids": [],
            "error": "获取 Access Token 失败",
            "errors": ["获取 Access Token 失败"],
        }

    headers = {
        'Authorization': f'Bearer {access_token}',
        'Content-Type': 'application/json'
    }

    # Graph API 不支持一次性批量删除所有邮件，需要逐个删除
    # 但可以使用 batch 请求来优化
    # https://learn.microsoft.com/en-us/graph/json-batching

    # 限制每批次请求数量（Graph API 限制为 20）
    BATCH_SIZE = 20
    success_count = 0
    failed_count = 0
    deleted_ids: List[str] = []
    errors = []

    for i in range(0, len(message_ids), BATCH_SIZE):
        batch = message_ids[i:i + BATCH_SIZE]

        # 构造 batch 请求 body
        batch_requests = []
        for idx, msg_id in enumerate(batch):
            batch_requests.append({
                "id": str(idx),
                "method": "DELETE",
                "url": f"/me/messages/{msg_id}"
            })

        try:
            response = request_with_proxy_failover(
                'post',
                "https://graph.microsoft.com/v1.0/$batch",
                headers=headers,
                json={"requests": batch_requests},
                timeout=30,
                proxy_url=proxy_url,
                fallback_proxy_urls=fallback_proxy_urls,
            )

            if response.status_code == 200:
                results = response.json().get("responses", [])
                for res in results:
                    msg_id = batch[int(res['id'])]
                    status_code = int(res.get("status") or 0)
                    if status_code in (200, 204):
                        success_count += 1
                        deleted_ids.append(str(msg_id))
                    else:
                        failed_count += 1
                        error_body = res.get('body') or ''
                        message = graph_delete_error_text(status_code, error_body)
                        errors.append({
                            'id': str(msg_id),
                            'error': build_error_payload(
                                'EMAIL_DELETE_REAUTH_REQUIRED' if is_graph_delete_reauthorization_error(status_code, error_body) else 'EMAIL_DELETE_FAILED',
                                message,
                                'GraphAPIError',
                                status_code or 500,
                                error_body or '批处理返回空响应',
                            ),
                        })
            else:
                failed_count += len(batch)
                error_body = get_response_details(response)
                message = graph_delete_error_text(response.status_code, error_body)
                error_payload = build_error_payload(
                    'EMAIL_DELETE_REAUTH_REQUIRED' if is_graph_delete_reauthorization_error(response.status_code, error_body) else 'EMAIL_DELETE_FAILED',
                    message,
                    'GraphAPIError',
                    response.status_code,
                    error_body,
                )
                errors.extend({'id': str(message_id), 'error': error_payload} for message_id in batch)

        except Exception as e:
            failed_count += len(batch)
            error_payload = build_error_payload(
                'EMAIL_DELETE_FAILED',
                f'删除邮件失败：{sanitize_error_details(str(e))[:300]}',
                type(e).__name__,
                500,
                str(e),
            )
            errors.extend({'id': str(message_id), 'error': error_payload} for message_id in batch)

    first_error = ''
    if errors:
        nested = errors[0].get('error') if isinstance(errors[0], dict) else errors[0]
        if isinstance(nested, dict):
            first_error = str(nested.get('message') or '')
        else:
            first_error = str(nested or '')
    result = {
        "success": failed_count == 0,
        "success_count": success_count,
        "failed_count": failed_count,
        "deleted_ids": deleted_ids,
        "updated_ids": deleted_ids,
        "errors": errors,
    }
    if first_error:
        result['error'] = first_error
    return result


def move_emails_graph(client_id: str, refresh_token: str, message_ids: List[str],
                      destination_id: str = 'inbox', proxy_url: str = None,
                      fallback_proxy_urls: List[str] = None) -> Dict[str, Any]:
    """通过 Graph API 批量将邮件移动到目标文件夹（默认收件箱）。"""
    normalized_ids = [str(message_id or '').strip() for message_id in (message_ids or []) if str(message_id or '').strip()]
    target = str(destination_id or 'inbox').strip() or 'inbox'
    if not normalized_ids:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': 0,
            'moved_ids': [],
            'updated_ids': [],
            'deleted_ids': [],
            'moved_id_map': {},
            'errors': ['message_ids 不能为空'],
        }

    access_token = get_access_token_graph(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(normalized_ids),
            'moved_ids': [],
            'updated_ids': [],
            'deleted_ids': [],
            'moved_id_map': {},
            'error': '获取 Access Token 失败',
            'errors': ['获取 Access Token 失败'],
        }

    headers = {
        'Authorization': f'Bearer {access_token}',
        'Content-Type': 'application/json',
    }
    batch_size = 20
    moved_ids: List[str] = []
    moved_id_map: Dict[str, str] = {}
    errors: List[Any] = []

    for index in range(0, len(normalized_ids), batch_size):
        batch = normalized_ids[index:index + batch_size]
        batch_requests = []
        for batch_index, message_id in enumerate(batch):
            batch_requests.append({
                'id': str(batch_index),
                'method': 'POST',
                'url': f'/me/messages/{quote(message_id, safe="")}/move',
                'headers': {'Content-Type': 'application/json'},
                'body': {'destinationId': target},
            })

        try:
            response = request_with_proxy_failover(
                'post',
                'https://graph.microsoft.com/v1.0/$batch',
                headers=headers,
                json={'requests': batch_requests},
                timeout=HTTP_REQUEST_TIMEOUT,
                proxy_url=proxy_url,
                fallback_proxy_urls=fallback_proxy_urls,
            )
        except Exception as exc:
            errors.extend({
                'id': message_id,
                'error': build_error_payload(
                    'EMAIL_MOVE_FAILED',
                    '移动邮件失败',
                    type(exc).__name__,
                    500,
                    str(exc)
                )
            } for message_id in batch)
            continue

        if response.status_code != 200:
            error_payload = build_error_payload(
                'EMAIL_MOVE_FAILED',
                '移动邮件失败',
                'GraphAPIError',
                response.status_code,
                get_response_details(response)
            )
            errors.extend({'id': message_id, 'error': error_payload} for message_id in batch)
            continue

        response_items = response.json().get('responses', [])
        response_map = {str(item.get('id')): item for item in response_items}
        for batch_index, message_id in enumerate(batch):
            item = response_map.get(str(batch_index))
            status_code = int(item.get('status', 0) or 0) if item else 0
            if status_code in {200, 201, 202}:
                moved_ids.append(message_id)
                body = item.get('body') if item else None
                if isinstance(body, dict):
                    new_id = str(body.get('id') or '').strip()
                    if new_id:
                        moved_id_map[message_id] = new_id
                continue

            error_body = item.get('body') if item else ''
            errors.append({
                'id': message_id,
                'error': build_error_payload(
                    'EMAIL_MOVE_FAILED',
                    '移动邮件失败',
                    'GraphAPIError',
                    status_code or 500,
                    error_body or '批处理返回空响应'
                )
            })

    success_count = len(moved_ids)
    failed_count = len(normalized_ids) - success_count
    return {
        'success': failed_count == 0,
        'success_count': success_count,
        'failed_count': failed_count,
        'moved_ids': moved_ids,
        'updated_ids': moved_ids,
        'deleted_ids': moved_ids,
        'moved_id_map': moved_id_map,
        'errors': errors,
    }


def delete_emails_imap(email_addr: str, client_id: str, refresh_token: str, message_ids: List[str], server: str,
                       proxy_url: str = None, fallback_proxy_urls: List[str] = None,
                       items: List[Dict[str, Any]] = None) -> Dict[str, Any]:
    """通过 OAuth IMAP 删除邮件（永久删除）。"""
    normalized_items = list(items or [])
    if not normalized_items:
        for message_id in message_ids or []:
            text_id = str(message_id or '').strip()
            if not text_id:
                continue
            normalized_items.append({
                'id': text_id,
                'folder': 'inbox',
                'id_mode': 'uid',
            })

    result = delete_emails_imap_batch(
        email_addr,
        client_id,
        refresh_token,
        normalized_items,
        server,
        proxy_url,
        fallback_proxy_urls,
    )
    if result.get('errors') and not result.get('error'):
        first_error = result['errors'][0]
        if isinstance(first_error, dict):
            nested = first_error.get('error')
            if isinstance(nested, dict):
                result['error'] = nested.get('message') or nested
            else:
                result['error'] = nested or first_error
        else:
            result['error'] = first_error
    return result


VALID_MAIL_FOLDERS = {'inbox', 'junkemail', 'deleteditems', 'all'}


def is_custom_mail_folder_storage_key(folder: str) -> bool:
    value = str(folder or '').strip().lower()
    return value.startswith('graph:') or value.startswith('imap:')


def normalize_folder_name(folder: str) -> str:
    raw = str(folder or 'inbox').strip()
    lower = raw.lower()
    if lower.startswith('graph:'):
        folder_id = raw[6:].strip()
        return f'graph:{folder_id}' if folder_id else 'inbox'
    if lower.startswith('imap:'):
        mailbox = raw[5:].strip()
        return f'imap:{mailbox}' if mailbox else 'inbox'
    value = lower
    if value in {'both', 'combined'}:
        return 'all'
    if value in {'trash'}:
        return 'deleteditems'
    return value or 'inbox'


def build_graph_folder_storage_key(folder_id: str) -> str:
    return f'graph:{str(folder_id or "").strip()}'


def build_imap_folder_storage_key(mailbox: str) -> str:
    return f'imap:{str(mailbox or "").strip()}'


def get_query_arg_preserve_plus(name: str, default: str = '') -> str:
    raw_query = request.query_string.decode('utf-8', errors='ignore')
    if raw_query:
        for chunk in raw_query.split('&'):
            if not chunk:
                continue
            key, sep, value = chunk.partition('=')
            if unquote(key) == name:
                return unquote(value) if sep else ''
    return request.args.get(name, default)


def normalize_email_action_items(raw_items: Any, fallback_folder: str = 'inbox') -> List[Dict[str, str]]:
    normalized_items: List[Dict[str, str]] = []
    for raw_item in raw_items or []:
        if isinstance(raw_item, dict):
            message_id = str(raw_item.get('id') or raw_item.get('message_id') or '').strip()
            folder = normalize_folder_name(raw_item.get('folder', fallback_folder))
            id_mode = str(raw_item.get('id_mode') or '').strip().lower()
        else:
            message_id = str(raw_item or '').strip()
            folder = normalize_folder_name(fallback_folder)
            id_mode = ''

        if not message_id:
            continue

        normalized_items.append({
            'id': message_id,
            'folder': folder,
            'id_mode': id_mode,
        })
    return normalized_items


def merge_email_action_results(results: List[Dict[str, Any]]) -> Dict[str, Any]:
    merged_updated_ids: List[str] = []
    merged_deleted_ids: List[str] = []
    merged_errors: List[Any] = []
    success_count = 0
    failed_count = 0

    for result in results or []:
        success_count += int(result.get('success_count', 0) or 0)
        failed_count += int(result.get('failed_count', 0) or 0)
        merged_updated_ids.extend([str(item) for item in (result.get('updated_ids') or []) if str(item)])
        merged_deleted_ids.extend([str(item) for item in (result.get('deleted_ids') or []) if str(item)])
        merged_errors.extend(result.get('errors') or [])

    deduped_updated_ids = list(dict.fromkeys(merged_updated_ids))
    deduped_deleted_ids = list(dict.fromkeys(merged_deleted_ids or deduped_updated_ids))
    merged_result = {
        'success': failed_count == 0,
        'success_count': success_count,
        'failed_count': failed_count,
        'updated_ids': deduped_updated_ids,
        'deleted_ids': deduped_deleted_ids,
        'errors': merged_errors,
    }
    if merged_errors:
        merged_result['error'] = merged_errors[0]
    return merged_result


def mark_retained_normal_mail_rows_read_requested(account: Dict[str, Any],
                                                  items: List[Dict[str, str]],
                                                  is_read: bool = True,
                                                  fallback_id_mode: str = '',
                                                  db=None) -> int:
    account_id = int((account or {}).get('id') or 0)
    if not account_id:
        return 0

    keys = []
    seen_keys = set()
    for item in items or []:
        message_id = str((item or {}).get('id') or '').strip()
        if not message_id:
            continue
        id_mode = str((item or {}).get('id_mode') or fallback_id_mode or '').strip().lower()
        key = (account_id, message_id, id_mode)
        if key in seen_keys:
            continue
        seen_keys.add(key)
        keys.append(key)

    if not keys:
        return 0

    database = db or get_db()
    updated_count = 0
    read_value = 1 if is_read else 0
    for account_id, message_id, id_mode in keys:
        if id_mode:
            cursor = database.execute(
                '''
                UPDATE retained_normal_mail_messages
                SET is_read = ?, updated_at = CURRENT_TIMESTAMP
                WHERE account_id = ? AND provider_message_id = ? AND id_mode = ?
                ''',
                (read_value, account_id, message_id, id_mode)
            )
        else:
            cursor = database.execute(
                '''
                UPDATE retained_normal_mail_messages
                SET is_read = ?, updated_at = CURRENT_TIMESTAMP
                WHERE account_id = ? AND provider_message_id = ?
                ''',
                (read_value, account_id, message_id)
            )
        updated_count += max(0, cursor.rowcount or 0)
    database.commit()
    if updated_count:
        notify_account_unread_count_changed(account_id)
    return updated_count


def mark_retained_normal_mail_rows_read(account: Dict[str, Any], items: List[Dict[str, str]],
                                        result: Dict[str, Any], fallback_id_mode: str = '',
                                        is_read: bool = True, db=None) -> int:
    account_id = int((account or {}).get('id') or 0)
    updated_ids = {
        str(message_id or '').strip()
        for message_id in (result or {}).get('updated_ids') or []
        if str(message_id or '').strip()
    }
    if not account_id or not updated_ids:
        return 0

    keys = []
    seen_keys = set()
    for item in items or []:
        message_id = str((item or {}).get('id') or '').strip()
        if message_id not in updated_ids:
            continue

        folder = normalize_folder_name((item or {}).get('folder', 'inbox'))
        id_mode = str((item or {}).get('id_mode') or fallback_id_mode or '').strip().lower()
        if not id_mode:
            continue

        key = (account_id, folder, message_id, id_mode)
        if key in seen_keys:
            continue
        seen_keys.add(key)
        keys.append(key)

    if not keys:
        return 0

    database = db or get_db()
    updated_count = 0
    read_value = 1 if is_read else 0
    for key in keys:
        cursor = database.execute(
            '''
            UPDATE retained_normal_mail_messages
            SET is_read = ?, updated_at = CURRENT_TIMESTAMP
            WHERE account_id = ? AND provider_message_id = ? AND id_mode = ?
            ''',
            (read_value, key[0], key[2], key[3])
        )
        updated_count += max(0, cursor.rowcount or 0)
    database.commit()
    return updated_count


def mark_retained_normal_mail_rows_flagged(account: Dict[str, Any], items: List[Dict[str, str]],
                                           result: Dict[str, Any], flagged: bool = True,
                                           fallback_id_mode: str = '', db=None) -> int:
    account_id = int((account or {}).get('id') or 0)
    updated_ids = {
        str(message_id or '').strip()
        for message_id in (result or {}).get('updated_ids') or []
        if str(message_id or '').strip()
    }
    if not account_id or not updated_ids:
        return 0

    keys = []
    seen_keys = set()
    for item in items or []:
        message_id = str((item or {}).get('id') or '').strip()
        if message_id not in updated_ids:
            continue

        folder = normalize_folder_name((item or {}).get('folder', 'inbox'))
        id_mode = str((item or {}).get('id_mode') or fallback_id_mode or '').strip().lower()
        if not id_mode:
            continue

        key = (account_id, folder, message_id, id_mode)
        if key in seen_keys:
            continue
        seen_keys.add(key)
        keys.append(key)

    if not keys:
        return 0

    database = db or get_db()
    updated_count = 0
    flagged_value = 1 if flagged else 0
    for key in keys:
        cursor = database.execute(
            '''
            UPDATE retained_normal_mail_messages
            SET is_flagged = ?, updated_at = CURRENT_TIMESTAMP
            WHERE account_id = ? AND folder = ? AND provider_message_id = ? AND id_mode = ?
            ''',
            (flagged_value, *key)
        )
        updated_count += max(0, cursor.rowcount or 0)
    database.commit()
    return updated_count


def get_successfully_deleted_message_ids(result: Dict[str, Any], requested_ids: List[str]) -> List[str]:
    if not (result or {}).get('success'):
        return []

    for field_name in ('deleted_ids', 'updated_ids'):
        explicit_ids = [
            str(message_id or '').strip()
            for message_id in (result or {}).get(field_name) or []
            if str(message_id or '').strip()
        ]
        if explicit_ids:
            return list(dict.fromkeys(explicit_ids))

    normalized_requested = [
        str(message_id or '').strip()
        for message_id in requested_ids or []
        if str(message_id or '').strip()
    ]
    if not normalized_requested:
        return []

    success_count = int((result or {}).get('success_count', len(normalized_requested)) or 0)
    failed_count = int((result or {}).get('failed_count', 0) or 0)
    if failed_count == 0 and success_count == len(normalized_requested):
        return list(dict.fromkeys(normalized_requested))
    return []


def delete_retained_normal_mail_rows(account: Dict[str, Any], requested_ids: List[str],
                                     result: Dict[str, Any], fallback_id_mode: str = '',
                                     db=None) -> int:
    account_id = int((account or {}).get('id') or 0)
    deleted_ids = get_successfully_deleted_message_ids(result, requested_ids)
    if not account_id or not deleted_ids:
        return 0

    database = db or get_db()
    id_mode = str(fallback_id_mode or '').strip().lower()
    deleted_count = 0
    for message_id in deleted_ids:
        if id_mode:
            cursor = database.execute(
                '''
                DELETE FROM retained_normal_mail_messages
                WHERE account_id = ? AND provider_message_id = ? AND id_mode = ?
                ''',
                (account_id, message_id, id_mode)
            )
        else:
            cursor = database.execute(
                '''
                DELETE FROM retained_normal_mail_messages
                WHERE account_id = ? AND provider_message_id = ?
                ''',
                (account_id, message_id)
            )
        deleted_count += max(0, cursor.rowcount or 0)
    database.commit()
    if deleted_count:
        notify_account_unread_count_changed(account_id)
    return deleted_count


def split_email_action_items_by_method(items: List[Dict[str, str]], method: str) -> tuple[List[Dict[str, str]], List[Dict[str, str]]]:
    graph_items = []
    imap_items = []
    for item in items:
        id_mode = str(item.get('id_mode') or '').strip().lower()
        if id_mode == 'graph':
            graph_items.append(item)
        elif id_mode in {'uid', 'sequence'}:
            imap_items.append(item)
        elif method == 'graph':
            graph_items.append(item)
        else:
            imap_items.append(item)
    return graph_items, imap_items


def mark_imap_account_emails_read(account: Dict[str, Any], items: List[Dict[str, str]],
                                  proxy_url: str, is_read: bool = True) -> Dict[str, Any]:
    result = mark_emails_read_imap_generic_result(
        account['email'],
        account.get('imap_password', ''),
        account.get('imap_host', ''),
        items,
        account.get('imap_port', 993),
        account.get('provider', 'custom'),
        proxy_url,
        is_read=is_read,
    )
    mark_retained_normal_mail_rows_read(
        account, items, result, fallback_id_mode='uid', is_read=is_read
    )
    return result


def mark_graph_items_read(account: Dict[str, Any], items: List[Dict[str, str]],
                          proxy_url: str, fallback_proxy_urls: List[str],
                          is_read: bool = True) -> Dict[str, Any]:
    result = mark_emails_read_graph_result(
        account['client_id'],
        account['refresh_token'],
        [item['id'] for item in items],
        proxy_url,
        fallback_proxy_urls,
        is_read=is_read,
    )
    mark_retained_normal_mail_rows_read(
        account, items, result, fallback_id_mode='graph', is_read=is_read
    )
    return result


def mark_oauth_imap_items_read(account: Dict[str, Any], items: List[Dict[str, str]],
                               proxy_url: str, fallback_proxy_urls: List[str],
                               is_read: bool = True) -> Dict[str, Any]:
    result = mark_emails_read_imap_batch(
        account['email'], account['client_id'], account['refresh_token'],
        items, IMAP_SERVER_NEW, proxy_url, fallback_proxy_urls, is_read=is_read,
    )
    if not result.get('success') and result.get('success_count', 0) == 0:
        result = mark_emails_read_imap_batch(
            account['email'], account['client_id'], account['refresh_token'],
            items, IMAP_SERVER_OLD, proxy_url, fallback_proxy_urls, is_read=is_read,
        )
    mark_retained_normal_mail_rows_read(
        account, items, result, fallback_id_mode='uid', is_read=is_read
    )
    return result


def remember_retained_self_copy(account: Dict[str, Any], item: Dict[str, Any]) -> None:
    account_id = int((account or {}).get('id') or 0)
    message_id = str((item or {}).get('id') or '').strip()
    folder = normalize_folder_name((item or {}).get('folder') or 'inbox')
    if not account_id or not message_id or not is_self_copy_receipt_folder(folder):
        return
    id_mode = str((item or {}).get('id_mode') or '').strip().lower()
    params: List[Any] = [account_id, message_id, folder]
    mode_sql = ''
    if id_mode:
        mode_sql = ' AND id_mode = ?'
        params.append(id_mode)
    database = get_db()
    database.execute(
        f'''
        UPDATE retained_normal_mail_messages
        SET is_self_copy = 1, updated_at = CURRENT_TIMESTAMP
        WHERE account_id = ? AND provider_message_id = ? AND folder = ?{mode_sql}
        ''',
        params,
    )
    database.commit()


def mark_unread_self_copies_read(account: Dict[str, Any], items: List[Dict[str, Any]]) -> None:
    pending = []
    for item in items or []:
        if not isinstance(item, dict) or not item.get('is_self_copy'):
            continue
        folder = normalize_folder_name(item.get('folder') or 'inbox')
        if not is_self_copy_receipt_folder(folder):
            continue
        if coerce_mail_is_read(item.get('is_read')) is not False:
            continue
        message_id = str(item.get('id') or '').strip()
        if not message_id:
            continue
        pending.append({
            'id': message_id,
            'folder': folder,
            'id_mode': str(item.get('id_mode') or '').strip().lower(),
            'source': item,
        })
    if not pending or not account:
        return
    try:
        proxy_url = get_account_proxy_url(account)
        fallback_proxy_urls = get_account_proxy_failover_urls(account)
        action_items = [
            {'id': item['id'], 'folder': item['folder'], 'id_mode': item['id_mode']}
            for item in pending
        ]
        updated_ids = set()
        if account.get('account_type') == 'imap':
            result = mark_imap_account_emails_read(account, action_items, proxy_url, is_read=True)
            updated_ids.update(str(message_id) for message_id in (result.get('updated_ids') or []))
        else:
            graph_items, imap_items = split_email_action_items_by_method(action_items, 'graph')
            results = []
            if graph_items:
                results.append(mark_graph_items_read(
                    account, graph_items, proxy_url, fallback_proxy_urls, is_read=True
                ))
            if imap_items:
                results.append(mark_oauth_imap_items_read(
                    account, imap_items, proxy_url, fallback_proxy_urls, is_read=True
                ))
            for result in results:
                updated_ids.update(str(message_id) for message_id in (result.get('updated_ids') or []))
        for item in pending:
            if item['id'] in updated_ids:
                item['source']['is_read'] = True
    except Exception:
        app.logger.warning(
            '自发副本标已读失败: account=%s',
            (account or {}).get('email', ''),
            exc_info=True,
        )


def settle_fetched_self_copies(account: Dict[str, Any], emails: List[Dict[str, Any]], folder: str) -> None:
    if not emails or not is_self_copy_receipt_folder(folder):
        annotate_self_copy_items((account or {}).get('email'), emails, default_folder=folder)
        return
    try:
        annotate_self_copy_items((account or {}).get('email'), emails, default_folder=folder)
        for item in emails:
            if not item.get('is_self_copy'):
                continue
            try:
                remember_retained_self_copy(account, item)
            except Exception:
                app.logger.warning(
                    '记录自发副本失败: account=%s message_id=%s',
                    (account or {}).get('email', ''),
                    item.get('id', ''),
                    exc_info=True,
                )
        mark_unread_self_copies_read(account, emails)
    except Exception:
        app.logger.warning(
            '处理自发副本失败: account=%s folder=%s',
            (account or {}).get('email', ''),
            folder,
            exc_info=True,
        )


def mark_imap_account_emails_flagged(account: Dict[str, Any], items: List[Dict[str, str]],
                                     flagged: bool, proxy_url: str) -> Dict[str, Any]:
    result = mark_emails_flag_imap_generic_result(
        account['email'],
        account.get('imap_password', ''),
        account.get('imap_host', ''),
        items,
        flagged=flagged,
        imap_port=account.get('imap_port', 993),
        provider=account.get('provider', 'custom'),
        proxy_url=proxy_url,
    )
    mark_retained_normal_mail_rows_flagged(account, items, result, flagged=flagged, fallback_id_mode='uid')
    return result


def mark_graph_items_flagged(account: Dict[str, Any], items: List[Dict[str, str]],
                             flagged: bool, proxy_url: str,
                             fallback_proxy_urls: List[str]) -> Dict[str, Any]:
    result = mark_emails_flag_graph_result(
        account['client_id'],
        account['refresh_token'],
        [item['id'] for item in items],
        flagged=flagged,
        proxy_url=proxy_url,
        fallback_proxy_urls=fallback_proxy_urls,
    )
    mark_retained_normal_mail_rows_flagged(account, items, result, flagged=flagged, fallback_id_mode='graph')
    return result


def mark_oauth_imap_items_flagged(account: Dict[str, Any], items: List[Dict[str, str]],
                                  flagged: bool, proxy_url: str,
                                  fallback_proxy_urls: List[str]) -> Dict[str, Any]:
    result = mark_emails_flag_imap_batch(
        account['email'], account['client_id'], account['refresh_token'],
        items, flagged=flagged, server=IMAP_SERVER_NEW, proxy_url=proxy_url,
        fallback_proxy_urls=fallback_proxy_urls,
    )
    if not result.get('success') and result.get('success_count', 0) == 0:
        result = mark_emails_flag_imap_batch(
            account['email'], account['client_id'], account['refresh_token'],
            items, flagged=flagged, server=IMAP_SERVER_OLD, proxy_url=proxy_url,
            fallback_proxy_urls=fallback_proxy_urls,
        )
    mark_retained_normal_mail_rows_flagged(account, items, result, flagged=flagged, fallback_id_mode='uid')
    return result


def delete_imap_account_emails(account: Dict[str, Any], items: List[Dict[str, str]],
                               proxy_url: str) -> Dict[str, Any]:
    result = delete_emails_imap_generic_result(
        account['email'],
        account.get('imap_password', ''),
        account.get('imap_host', ''),
        items,
        account.get('imap_port', 993),
        account.get('provider', 'custom'),
        proxy_url,
    )
    delete_retained_normal_mail_rows(
        account,
        [item['id'] for item in items],
        result,
        fallback_id_mode='uid',
    )
    return result


def delete_graph_items(account: Dict[str, Any], items: List[Dict[str, str]],
                       proxy_url: str, fallback_proxy_urls: List[str]) -> Dict[str, Any]:
    result = delete_emails_graph(
        account['client_id'],
        account['refresh_token'],
        [item['id'] for item in items],
        proxy_url,
        fallback_proxy_urls,
    )
    delete_retained_normal_mail_rows(
        account,
        [item['id'] for item in items],
        result,
        fallback_id_mode='graph',
    )
    return result


def delete_oauth_imap_items(account: Dict[str, Any], items: List[Dict[str, str]],
                            proxy_url: str, fallback_proxy_urls: List[str]) -> Dict[str, Any]:
    result = delete_emails_imap(
        account['email'],
        account['client_id'],
        account['refresh_token'],
        [item['id'] for item in items],
        IMAP_SERVER_NEW,
        proxy_url,
        fallback_proxy_urls,
        items=items,
    )
    if not result.get('success') and result.get('success_count', 0) == 0:
        result = delete_emails_imap(
            account['email'],
            account['client_id'],
            account['refresh_token'],
            [item['id'] for item in items],
            IMAP_SERVER_OLD,
            proxy_url,
            fallback_proxy_urls,
            items=items,
        )
    delete_retained_normal_mail_rows(
        account,
        [item['id'] for item in items],
        result,
        fallback_id_mode='uid',
    )
    return result


TRUSTED_SENDER_EMAIL_RE = re.compile(r'^[^@\s]+@[^@\s]+\.[^@\s]+$')


def parse_trusted_sender_email(value: Any) -> str:
    """从发件人字段解析可写入信任列表的邮箱地址。"""
    if isinstance(value, dict):
        nested = value.get('emailAddress') if isinstance(value.get('emailAddress'), dict) else value
        candidate = nested.get('address') or nested.get('email') or ''
        text = str(candidate or '').strip().lower()
    else:
        text = str(value or '').strip()
        if not text:
            return ''
        _name, addr = email.utils.parseaddr(text)
        text = (addr or text).strip().lower()
    if TRUSTED_SENDER_EMAIL_RE.match(text):
        return text
    return ''


def normalize_email_move_trust_items(raw_items: Any, fallback_folder: str = 'junkemail') -> List[Dict[str, str]]:
    normalized_items: List[Dict[str, str]] = []
    for raw_item in raw_items or []:
        if isinstance(raw_item, dict):
            message_id = str(raw_item.get('id') or raw_item.get('message_id') or '').strip()
            folder = normalize_folder_name(raw_item.get('folder', fallback_folder))
            id_mode = str(raw_item.get('id_mode') or '').strip().lower()
            sender = parse_trusted_sender_email(
                raw_item.get('from')
                or raw_item.get('sender')
                or raw_item.get('from_email')
                or ''
            )
        else:
            message_id = str(raw_item or '').strip()
            folder = normalize_folder_name(fallback_folder)
            id_mode = ''
            sender = ''

        if not message_id:
            continue

        normalized_items.append({
            'id': message_id,
            'folder': folder,
            'id_mode': id_mode,
            'from': sender,
        })
    return normalized_items


def upsert_account_trusted_senders(account_id: int, sender_emails: List[str], db=None) -> List[str]:
    account_key = int(account_id or 0)
    if not account_key:
        return []

    normalized = []
    seen = set()
    for value in sender_emails or []:
        address = parse_trusted_sender_email(value)
        if not address or address in seen:
            continue
        seen.add(address)
        normalized.append(address)
    if not normalized:
        return []

    database = db or get_db()
    for address in normalized:
        database.execute(
            '''
            INSERT INTO account_trusted_senders (account_id, sender_email, updated_at)
            VALUES (?, ?, CURRENT_TIMESTAMP)
            ON CONFLICT(account_id, sender_email) DO UPDATE SET
                updated_at = CURRENT_TIMESTAMP
            ''',
            (account_key, address)
        )
    database.commit()
    return normalized


def list_account_trusted_senders(account_id: int, db=None) -> List[str]:
    account_key = int(account_id or 0)
    if not account_key:
        return []
    database = db or get_db()
    rows = database.execute(
        '''
        SELECT sender_email
        FROM account_trusted_senders
        WHERE account_id = ?
        ORDER BY sender_email ASC
        ''',
        (account_key,)
    ).fetchall()
    return [str(row['sender_email'] or '').strip().lower() for row in rows if row['sender_email']]


def move_imap_account_emails_to_inbox(account: Dict[str, Any], items: List[Dict[str, str]],
                                      proxy_url: str, *, safe_move: bool = False) -> Dict[str, Any]:
    result = move_emails_imap_generic_result(
        account['email'],
        account.get('imap_password', ''),
        account.get('imap_host', ''),
        items,
        account.get('imap_port', 993),
        account.get('provider', 'custom'),
        proxy_url,
        target_folder='inbox',
        **({'safe_move': True} if safe_move else {}),
    )
    clear_retained_rows_for_moved_emails(account, items, result, fallback_id_mode='uid')
    return result


def move_graph_items_to_inbox(account: Dict[str, Any], items: List[Dict[str, str]],
                              proxy_url: str, fallback_proxy_urls: List[str]) -> Dict[str, Any]:
    result = move_emails_graph(
        account['client_id'],
        account['refresh_token'],
        [item['id'] for item in items],
        destination_id='inbox',
        proxy_url=proxy_url,
        fallback_proxy_urls=fallback_proxy_urls,
    )
    clear_retained_rows_for_moved_emails(account, items, result, fallback_id_mode='graph')
    return result


def move_oauth_imap_items_to_inbox(account: Dict[str, Any], items: List[Dict[str, str]],
                                   proxy_url: str, fallback_proxy_urls: List[str], *,
                                   safe_move: bool = False, imap_server: str = '') -> Dict[str, Any]:
    result = move_emails_imap_batch(
        account['email'],
        account['client_id'],
        account['refresh_token'],
        items,
        imap_server or IMAP_SERVER_NEW,
        proxy_url,
        fallback_proxy_urls,
        target_folder='inbox',
        **({'safe_move': True} if safe_move else {}),
    )
    if not imap_server and not safe_move and not result.get('success') and result.get('success_count', 0) == 0:
        result = move_emails_imap_batch(
            account['email'],
            account['client_id'],
            account['refresh_token'],
            items,
            IMAP_SERVER_OLD,
            proxy_url,
            fallback_proxy_urls,
            target_folder='inbox',
        )
    clear_retained_rows_for_moved_emails(account, items, result, fallback_id_mode='uid')
    return result


def clear_retained_rows_for_moved_emails(account: Dict[str, Any], items: List[Dict[str, str]],
                                         result: Dict[str, Any], fallback_id_mode: str = '',
                                         db=None) -> int:
    """按已成功移动的 message id 清理本地保留（支持部分成功）。"""
    moved_ids = [
        str(message_id or '').strip()
        for message_id in (
            (result or {}).get('moved_ids')
            or (result or {}).get('updated_ids')
            or (result or {}).get('deleted_ids')
            or []
        )
        if str(message_id or '').strip()
    ]
    account_id = account.get('id')
    if not account_id or not moved_ids:
        return 0
    database = db or get_db()
    moved_set = set(moved_ids)
    deleted_count = 0
    for item in items:
        if item['id'] not in moved_set:
            continue
        cursor = database.execute('''
            DELETE FROM retained_normal_mail_messages
            WHERE account_id = ? AND folder = ? AND provider_message_id = ? AND id_mode = ?
        ''', (account_id, item['folder'], item['id'], item.get('id_mode') or fallback_id_mode))
        deleted_count += max(0, cursor.rowcount or 0)
    database.commit()
    if deleted_count:
        notify_account_unread_count_changed(account_id)
    return deleted_count


def move_trusted_junk_emails(account, junk_result, trusted_senders, proxy_url, fallback_proxy_urls):
    """Move only matching mail fetched from this account's remote junk folder."""
    if not junk_result.get('success'):
        return set(), []
    candidates = {
        str(item['id']): item for item in junk_result.get('emails', [])
        if item.get('id') and item.get('folder') == 'junkemail'
        and parse_trusted_sender_email(item.get('from')) in trusted_senders
    }
    if not candidates:
        return set(), []

    items = [
        {'id': message_id, 'folder': 'junkemail', 'id_mode': item.get('id_mode') or ''}
        for message_id, item in candidates.items()
    ]
    if account.get('account_type') == 'imap':
        result = move_imap_account_emails_to_inbox(account, items, proxy_url, safe_move=True)
    elif junk_result.get('request_method') == 'graph':
        result = move_graph_items_to_inbox(account, items, proxy_url, fallback_proxy_urls)
    elif junk_result.get('request_method') == 'imap':
        result = move_oauth_imap_items_to_inbox(
            account, items, proxy_url, fallback_proxy_urls, safe_move=True,
            imap_server=IMAP_SERVER_OLD if junk_result.get('method') == 'IMAP (Old)' else IMAP_SERVER_NEW,
        )
    else:
        return set(), []

    moved = set(result.get('moved_ids') or ()) & candidates.keys()
    id_map = result.get('moved_id_map') or {}
    inbox_items = [
        {**item, 'id': id_map[message_id], 'folder': 'inbox'}
        for message_id, item in candidates.items() if message_id in moved and id_map.get(message_id)
    ]
    if len(moved) < len(items):
        app.logger.warning('Trusted junk move incomplete for account %s (%s/%s moved)',
                           account.get('id'), len(moved), len(items))
    return moved, inbox_items


def coerce_mail_is_read(value: Any) -> bool:
    """把 Graph/IMAP/SQLite 里各种已读标记收成布尔值。"""
    if isinstance(value, str):
        normalized = value.strip().lower()
        if normalized in {'0', 'false', 'no', 'off', 'unread', ''}:
            return False
        if normalized in {'1', 'true', 'yes', 'on', 'read'}:
            return True
        return False
    if value is None:
        return False
    return bool(value)


def coerce_mail_is_flagged(value: Any) -> bool:
    """把 Graph flag 对象 / IMAP / SQLite 里的星标收成布尔值。"""
    if isinstance(value, dict):
        status = str(value.get('flagStatus') or value.get('flag_status') or '').strip().lower()
        return status == 'flagged'
    if isinstance(value, str):
        normalized = value.strip().lower()
        return normalized in {'1', 'true', 'yes', 'on', 'flagged', 'flag'}
    if value is None:
        return False
    return bool(value)


def normalize_mail_status_filter(status: Any) -> str:
    normalized = str(status or 'all').strip().lower()
    return normalized if normalized in {'all', 'unread', 'read', 'flagged'} else 'all'


def build_retained_mail_status_sql(status: str) -> str:
    if status == 'unread':
        return 'AND COALESCE(is_read, 0) = 0'
    if status == 'read':
        return 'AND COALESCE(is_read, 0) != 0'
    if status == 'flagged':
        return 'AND COALESCE(is_flagged, 0) = 1'
    return ''


def coerce_email_list_body(item: Dict[str, Any]) -> tuple[str, str]:
    source = item or {}
    body = source.get('body')
    if isinstance(body, dict):
        content = str(body.get('content') or '')
        content_type = str(body.get('contentType') or source.get('body_type') or 'text').lower()
        return content, ('html' if 'html' in content_type else 'text')
    content = str(body or '') if isinstance(body, str) else ''
    body_type = str(source.get('body_type') or 'text').lower()
    if 'html' in body_type:
        return content, 'html'
    return content, 'text'


def strip_email_list_bodies(emails: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    for item in emails or []:
        if isinstance(item, dict):
            item.pop('body', None)
            item.pop('body_type', None)
    return emails


def normalize_email_list_item(item: Dict[str, Any], folder: str) -> Dict[str, Any]:
    row = dict(item or {})
    row['is_shopify_order'] = is_shopify_order(row)
    row['subject'] = row.get('subject', '无主题')
    row['from'] = row.get('from', '未知')
    row['to'] = str(row.get('to', '') or '')
    row['cc'] = str(row.get('cc', '') or '')
    row['date'] = row.get('date', '')
    if 'is_read' not in row and row.get('isRead') is not None:
        row['is_read'] = row.get('isRead')
    row['is_read'] = coerce_mail_is_read(row.get('is_read', False))
    if 'is_flagged' not in row and row.get('flag') is not None:
        row['is_flagged'] = coerce_mail_is_flagged(row.get('flag'))
    elif 'is_flagged' not in row and row.get('isFlagged') is not None:
        row['is_flagged'] = coerce_mail_is_flagged(row.get('isFlagged'))
    else:
        row['is_flagged'] = coerce_mail_is_flagged(row.get('is_flagged', False))
    row['has_attachments'] = bool(row.get('has_attachments', False))
    row['body_preview'] = row.get('body_preview', '')
    body, body_type = coerce_email_list_body(row)
    if body:
        row['body'] = body
        row['body_type'] = body_type
    else:
        row.pop('body', None)
        row.pop('body_type', None)
    row['folder'] = row.get('folder') or folder
    row['id_mode'] = row.get('id_mode', '')
    return row


def coerce_retained_mail_text(value: Any) -> str:
    if value is None:
        return ''
    if isinstance(value, (list, tuple, set)):
        return ', '.join(str(item).strip() for item in value if str(item).strip())
    return str(value)


def coerce_retained_mail_bool(value: Any) -> int:
    if isinstance(value, str):
        return 1 if value.strip().lower() in {'1', 'true', 'yes', 'on'} else 0
    return 1 if bool(value) else 0


def retained_mail_storage_folder(item: Dict[str, Any], request_folder: str,
                                 account: Optional[Dict[str, Any]] = None) -> str:
    folder_name = normalize_folder_name(request_folder)
    if is_custom_mail_folder_storage_key(folder_name):
        storage = folder_name
    elif folder_name == 'all':
        storage = normalize_folder_name((item or {}).get('folder', 'inbox'))
    else:
        storage = folder_name
    return canonical_mail_folder_storage_key(account, storage)


def build_retained_normal_mail_list_row(account_id: int, item: Dict[str, Any],
                                        request_folder: str,
                                        account: Optional[Dict[str, Any]] = None) -> Optional[Dict[str, Any]]:
    source = dict(item or {})
    provider_message_id = str(source.get('id') or '').strip()
    if not provider_message_id:
        return None

    storage_folder = retained_mail_storage_folder(source, request_folder, account)
    if not source.get('from') and source.get('sender'):
        source['from'] = source.get('sender')
    if not source.get('to') and source.get('recipients'):
        source['to'] = coerce_retained_mail_text(source.get('recipients'))
    if not source.get('date') and source.get('received_at'):
        source['date'] = source.get('received_at')

    normalized = normalize_email_list_item(source, storage_folder)
    normalized['folder'] = storage_folder
    body = coerce_retained_mail_text(normalized.get('body'))
    body_type = coerce_retained_mail_text(normalized.get('body_type')).strip().lower() or 'text'
    body_cached = 1 if body.strip() else 0
    sender = coerce_retained_mail_text(normalized.get('from')) or '未知'
    return {
        'account_id': account_id,
        'folder': normalized['folder'],
        'provider_message_id': provider_message_id,
        'id_mode': str(normalized.get('id_mode') or '').strip().lower(),
        'subject': coerce_retained_mail_text(normalized.get('subject')) or '无主题',
        'sender': sender,
        'sender_email': sender_email_from_header(sender),
        'internet_message_id': normalize_internet_message_id(
            source.get('internet_message_id') or source.get('internetMessageId')
        ),
        'recipients': coerce_retained_mail_text(normalized.get('to')),
        'cc': coerce_retained_mail_text(normalized.get('cc')),
        'received_at': coerce_retained_mail_text(normalized.get('date')),
        'received_at_sort': retained_mail_received_at_sort(normalized.get('date')),
        'is_read': coerce_retained_mail_bool(normalized.get('is_read')),
        'is_flagged': coerce_retained_mail_bool(normalized.get('is_flagged')),
        'is_self_copy': retained_self_copy_value(
            (account or {}).get('email'), normalized, normalized.get('folder')
        ),
        'has_attachments': coerce_retained_mail_bool(normalized.get('has_attachments')),
        'body_preview': coerce_retained_mail_text(normalized.get('body_preview')),
        'body': body if body_cached else '',
        'body_type': 'html' if 'html' in body_type else 'text',
        'body_cached': body_cached,
    }


RETAINED_MAIL_KEY_LOOKUP_CHUNK_SIZE = 200
RETAINED_MAIL_BODY_FETCH_LIMIT = 5


NORMAL_MAIL_LOCAL_RETENTION_SETTING_CACHE: Optional[bool] = None


def normalize_setting_bool(value: Any) -> bool:
    return str(value or '').strip().lower() in {'1', 'true', 'yes', 'on'}


def set_normal_mail_local_retention_enabled_cache(value: Any) -> bool:
    global NORMAL_MAIL_LOCAL_RETENTION_SETTING_CACHE
    NORMAL_MAIL_LOCAL_RETENTION_SETTING_CACHE = normalize_setting_bool(value)
    return NORMAL_MAIL_LOCAL_RETENTION_SETTING_CACHE


def clear_normal_mail_local_retention_enabled_cache():
    global NORMAL_MAIL_LOCAL_RETENTION_SETTING_CACHE
    NORMAL_MAIL_LOCAL_RETENTION_SETTING_CACHE = None


def is_normal_mail_local_retention_enabled() -> bool:
    if NORMAL_MAIL_LOCAL_RETENTION_SETTING_CACHE is None:
        set_normal_mail_local_retention_enabled_cache(
            get_setting('normal_mail_local_retention_enabled', 'false')
        )
    return bool(NORMAL_MAIL_LOCAL_RETENTION_SETTING_CACHE)


def retained_normal_mail_key(row: Dict[str, Any]) -> tuple:
    return (
        int(row.get('account_id') or 0),
        str(row.get('folder') or ''),
        str(row.get('provider_message_id') or ''),
        str(row.get('id_mode') or '').strip().lower(),
    )


def retained_mail_received_at_sort(value: Any) -> float:
    parsed = parse_email_datetime(str(value or ''))
    if not parsed:
        return 0.0
    return parsed.timestamp()


def retained_mail_new_message_identifier(row: Dict[str, Any]) -> Dict[str, str]:
    return {
        'id': str(row.get('provider_message_id') or ''),
        'folder': str(row.get('folder') or ''),
        'id_mode': str(row.get('id_mode') or ''),
    }


def query_existing_retained_normal_mail_keys(rows: List[Dict[str, Any]], db=None) -> set:
    if not rows:
        return set()

    database = db or get_db()
    existing_keys = set()
    for index in range(0, len(rows), RETAINED_MAIL_KEY_LOOKUP_CHUNK_SIZE):
        chunk = rows[index:index + RETAINED_MAIL_KEY_LOOKUP_CHUNK_SIZE]
        clauses = []
        params: List[Any] = [int(chunk[0]['account_id'])]
        for row in chunk:
            clauses.append('(folder = ? AND provider_message_id = ? AND id_mode = ?)')
            params.extend([row['folder'], row['provider_message_id'], row['id_mode']])
        result_rows = database.execute(
            f'''
            SELECT account_id, folder, provider_message_id, id_mode
            FROM retained_normal_mail_messages
            WHERE account_id = ? AND ({' OR '.join(clauses)})
            ''',
            params
        ).fetchall()
        existing_keys.update(retained_normal_mail_key(dict(row)) for row in result_rows)
    return existing_keys


def register_retained_mail_identity_sql(db) -> None:
    db.create_function('retained_mail_identity_key', 8, retained_mail_identity_key)


def retained_list_row_identity(row: Dict[str, Any]) -> str:
    return retained_mail_identity_key(
        row.get('internet_message_id'),
        row.get('subject'),
        row.get('sender_email'),
        row.get('sender'),
        row.get('received_at_sort'),
        row.get('folder'),
        row.get('provider_message_id'),
        row.get('id_mode'),
    )


def find_retained_mail_identity_matches(database, row: Dict[str, Any]) -> List[Dict[str, Any]]:
    identity = retained_list_row_identity(row)
    if identity.startswith('p\t'):
        return []
    stored = database.execute(
        '''
        SELECT id, folder, provider_message_id, id_mode, subject, sender, sender_email,
               internet_message_id, received_at_sort, body, body_type, body_cached
        FROM retained_normal_mail_messages
        WHERE account_id = ?
        ''',
        (int(row.get('account_id') or 0),),
    ).fetchall()
    matches = []
    for item in stored:
        candidate = dict(item)
        if retained_list_row_identity(candidate) == identity:
            matches.append(candidate)
    return matches


def absorb_retained_mail_identity_matches(database, account: Dict[str, Any], row: Dict[str, Any]) -> Dict[str, Any]:
    """同一封信已有其他 ID 时，把备注和正文留到这次写入的那一行，并删掉旧行。"""
    matches = find_retained_mail_identity_matches(database, row)
    incoming_key = (
        str(row.get('folder') or ''),
        str(row.get('provider_message_id') or ''),
        str(row.get('id_mode') or '').strip().lower(),
    )
    others = [
        match for match in matches
        if (
            str(match.get('folder') or ''),
            str(match.get('provider_message_id') or ''),
            str(match.get('id_mode') or '').strip().lower(),
        ) != incoming_key
    ]
    if not others:
        return row
    prepared = dict(row)
    if not str(prepared.get('body') or '').strip():
        for match in others:
            if str(match.get('body') or '').strip():
                prepared['body'] = match.get('body') or ''
                prepared['body_type'] = match.get('body_type') or prepared.get('body_type') or 'text'
                prepared['body_cached'] = 1
                break
    from outlook_web.mail_identity import repoint_retained_mail_references
    account_id = int(prepared.get('account_id') or 0)
    account_email = str((account or {}).get('email') or '').strip().lower()
    for match in others:
        repoint_retained_mail_references(
            database,
            account_id=account_id,
            account_email=account_email,
            old=match,
            new=prepared,
        )
        database.execute('DELETE FROM retained_normal_mail_messages WHERE id = ?', (match['id'],))
    return prepared


def find_new_retained_normal_mail_identifiers(account: Dict[str, Any], folder: str,
                                              items: List[Dict[str, Any]], db=None) -> List[Dict[str, str]]:
    account_id = int((account or {}).get('id') or 0)
    if not account_id:
        return []

    unique_rows = []
    seen_keys = set()
    seen_identities = set()
    for item in items or []:
        row = build_retained_normal_mail_list_row(account_id, item, folder, account)
        if row is None:
            continue
        key = retained_normal_mail_key(row)
        identity = retained_list_row_identity(row)
        if key in seen_keys or identity in seen_identities:
            continue
        seen_keys.add(key)
        seen_identities.add(identity)
        unique_rows.append(row)

    database = db or get_db()
    existing_keys = query_existing_retained_normal_mail_keys(unique_rows, database)
    fresh = []
    for row in unique_rows:
        if retained_normal_mail_key(row) in existing_keys:
            continue
        if find_retained_mail_identity_matches(database, row):
            continue
        fresh.append(retained_mail_new_message_identifier(row))
    return fresh


def upsert_retained_normal_mail_list_items(account: Dict[str, Any], folder: str,
                                           items: List[Dict[str, Any]], db=None) -> int:
    account_id = int((account or {}).get('id') or 0)
    if not account_id:
        return 0

    rows = [
        row for row in (
            build_retained_normal_mail_list_row(account_id, item, folder, account)
            for item in (items or [])
        )
        if row is not None
    ]
    if not rows:
        return 0

    channel = 'imap' if get_account_authorization_type(account) == 'imap' else 'graph'
    grouped_rows: Dict[str, List[Dict[str, Any]]] = {}
    grouped_order: List[str] = []
    for row in rows:
        identity = retained_list_row_identity(row)
        if identity not in grouped_rows:
            grouped_rows[identity] = []
            grouped_order.append(identity)
        grouped_rows[identity].append(row)
    collapsed_rows = []
    for identity in grouped_order:
        grouped = grouped_rows[identity]
        if len(grouped) == 1:
            collapsed_rows.append(grouped[0])
            continue
        decorated = [
            {**item, 'id': index, 'last_synced_at': ''}
            for index, item in enumerate(grouped)
        ]
        winner = choose_retained_mail_winner(decorated, channel)
        collapsed_rows.append(grouped[int(winner.get('id') or 0)])
    rows = collapsed_rows

    database = db or get_db()
    rows = [absorb_retained_mail_identity_matches(database, account, row) for row in rows]
    database.executemany(
        '''
        INSERT INTO retained_normal_mail_messages (
            account_id, folder, provider_message_id, id_mode,
            subject, sender, sender_email, internet_message_id,
            recipients, cc, received_at, received_at_sort,
            is_read, is_flagged, is_self_copy, has_attachments, body_preview,
            body, body_type, body_cached, body_cached_at,
            list_cached, list_cached_at, last_synced_at, updated_at
        )
        VALUES (
            :account_id, :folder, :provider_message_id, :id_mode,
            :subject, :sender, :sender_email, :internet_message_id,
            :recipients, :cc, :received_at, :received_at_sort,
            :is_read, :is_flagged, :is_self_copy, :has_attachments, :body_preview,
            :body, :body_type, :body_cached,
            CASE WHEN :body_cached = 1 THEN CURRENT_TIMESTAMP ELSE NULL END,
            1, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP
        )
        ON CONFLICT(account_id, folder, provider_message_id, id_mode)
        DO UPDATE SET
            subject = excluded.subject,
            sender = excluded.sender,
            sender_email = excluded.sender_email,
            internet_message_id = CASE
                WHEN TRIM(COALESCE(excluded.internet_message_id, '')) != '' THEN excluded.internet_message_id
                ELSE retained_normal_mail_messages.internet_message_id
            END,
            recipients = excluded.recipients,
            cc = CASE
                WHEN TRIM(COALESCE(excluded.cc, '')) != '' THEN excluded.cc
                ELSE retained_normal_mail_messages.cc
            END,
            received_at = excluded.received_at,
            received_at_sort = excluded.received_at_sort,
            is_read = excluded.is_read,
            is_flagged = excluded.is_flagged,
            is_self_copy = CASE
                WHEN excluded.is_self_copy = 1 THEN 1
                ELSE retained_normal_mail_messages.is_self_copy
            END,
            has_attachments = excluded.has_attachments,
            body_preview = excluded.body_preview,
            body = CASE
                WHEN excluded.body_cached = 1 THEN excluded.body
                ELSE retained_normal_mail_messages.body
            END,
            body_type = CASE
                WHEN excluded.body_cached = 1 THEN excluded.body_type
                ELSE retained_normal_mail_messages.body_type
            END,
            body_cached = CASE
                WHEN excluded.body_cached = 1 THEN 1
                ELSE retained_normal_mail_messages.body_cached
            END,
            body_cached_at = CASE
                WHEN excluded.body_cached = 1 THEN CURRENT_TIMESTAMP
                ELSE retained_normal_mail_messages.body_cached_at
            END,
            list_cached = 1,
            list_cached_at = CURRENT_TIMESTAMP,
            last_synced_at = CURRENT_TIMESTAMP,
            updated_at = CURRENT_TIMESTAMP
        ''',
        rows
    )
    database.commit()
    notify_account_unread_count_changed(account_id)
    return len(rows)



RETAINED_MAIL_ATTACHMENT_METADATA_KEYS = (
    'id', 'name', 'content_type', 'contentType', 'size',
    'is_inline', 'isInline', 'content_id', 'contentId'
)


def normalize_retained_mail_attachment_value(value: Any) -> Any:
    if isinstance(value, (bytes, bytearray, memoryview)):
        return None
    if isinstance(value, dict):
        normalized_dict = {}
        for key, item in value.items():
            normalized = normalize_retained_mail_attachment_value(item)
            if normalized is not None:
                normalized_dict[str(key)] = normalized
        return normalized_dict
    if isinstance(value, (list, tuple, set)):
        normalized_list = []
        for item in value:
            normalized = normalize_retained_mail_attachment_value(item)
            if normalized is not None:
                normalized_list.append(normalized)
        return normalized_list
    try:
        json.dumps(value)
        return value
    except TypeError:
        return str(value)


def normalize_retained_mail_attachment_metadata(attachments: Any) -> List[Dict[str, Any]]:
    if not isinstance(attachments, list):
        return []

    metadata = []
    for attachment in attachments:
        if not isinstance(attachment, dict):
            continue
        item = {}
        for key in RETAINED_MAIL_ATTACHMENT_METADATA_KEYS:
            if key not in attachment:
                continue
            normalized = normalize_retained_mail_attachment_value(attachment.get(key))
            if normalized is not None:
                item[key] = normalized
        if 'content_type' not in item and item.get('contentType'):
            item['content_type'] = item['contentType']
        if 'is_inline' not in item and 'isInline' in item:
            item['is_inline'] = bool(item.get('isInline'))
        if 'content_id' not in item and item.get('contentId'):
            item['content_id'] = item['contentId']
        metadata.append(item)
    return metadata


def find_existing_retained_normal_mail_key(account_id: int, folder: str,
                                           provider_message_ids: List[str],
                                           preferred_id_modes: List[str], db=None) -> Optional[Dict[str, str]]:
    normalized_ids = []
    for value in provider_message_ids:
        message_id = str(value or '').strip()
        if message_id and message_id not in normalized_ids:
            normalized_ids.append(message_id)
    if not normalized_ids:
        return None

    database = db or get_db()
    placeholders = ','.join('?' for _ in normalized_ids)
    rows = database.execute(
        f'''
        SELECT provider_message_id, id_mode
        FROM retained_normal_mail_messages
        WHERE account_id = ? AND folder = ? AND provider_message_id IN ({placeholders})
        ''',
        [account_id, folder, *normalized_ids]
    ).fetchall()
    if not rows:
        return None

    preferred = [str(mode or '').strip().lower() for mode in preferred_id_modes]

    def sort_key(row) -> tuple:
        row_message_id = str(row['provider_message_id'] or '')
        row_id_mode = str(row['id_mode'] or '').strip().lower()
        try:
            message_index = normalized_ids.index(row_message_id)
        except ValueError:
            message_index = len(normalized_ids)
        try:
            mode_index = preferred.index(row_id_mode)
        except ValueError:
            mode_index = len(preferred)
        return message_index, mode_index

    selected = sorted(rows, key=sort_key)[0]
    return {
        'provider_message_id': str(selected['provider_message_id'] or ''),
        'id_mode': str(selected['id_mode'] or '').strip().lower(),
    }


def normalize_retained_detail_id_mode(method: str, detail_source: str,
                                      explicit_id_mode: str = '') -> str:
    query_id_mode = str(explicit_id_mode or '').strip().lower()
    if query_id_mode:
        return query_id_mode

    normalized_source = str(detail_source or '').strip().lower()
    if normalized_source == 'graph':
        return 'graph'
    return 'uid'


def retained_detail_preferred_id_modes(primary_id_mode: str, detail_source: str) -> List[str]:
    preferred = [primary_id_mode]
    if str(detail_source or '').strip().lower() != 'graph':
        preferred.extend(['uid', 'sequence', ''])
    preferred.extend(['graph', 'uid', 'sequence', ''])
    return list(dict.fromkeys(preferred))


def resolve_retained_normal_mail_detail_key(account_id: int, folder: str,
                                            request_message_id: str, detail: Dict[str, Any],
                                            id_mode: str, detail_source: str,
                                            db=None) -> Optional[Dict[str, str]]:
    detail_id = str((detail or {}).get('id') or '').strip()
    request_id = str(request_message_id or '').strip()
    provider_message_id = detail_id or request_id
    if not provider_message_id:
        return None

    existing_key = find_existing_retained_normal_mail_key(
        account_id,
        folder,
        [provider_message_id, request_id],
        retained_detail_preferred_id_modes(id_mode, detail_source),
        db=db,
    )
    return existing_key or {
        'provider_message_id': provider_message_id,
        'id_mode': id_mode,
    }


def build_retained_normal_mail_detail_row(account: Dict[str, Any], folder: str,
                                          request_message_id: str, detail: Dict[str, Any],
                                          id_mode: str, detail_source: str,
                                          db=None) -> Optional[Dict[str, Any]]:
    account_id = int((account or {}).get('id') or 0)
    if not account_id or not detail:
        return None

    storage_folder = normalize_folder_name(folder)
    key = resolve_retained_normal_mail_detail_key(
        account_id, storage_folder, request_message_id, detail, id_mode, detail_source, db=db
    )
    if not key:
        return None

    attachments = normalize_retained_mail_attachment_metadata(detail.get('attachments'))
    return {
        'account_id': account_id,
        'folder': storage_folder,
        'provider_message_id': key['provider_message_id'],
        'id_mode': key['id_mode'],
        'subject': coerce_retained_mail_text(detail.get('subject')) or '无主题',
        'sender': coerce_retained_mail_text(detail.get('from')) or '未知',
        'sender_email': sender_email_from_header(detail.get('from')),
        'internet_message_id': normalize_internet_message_id(
            detail.get('internet_message_id') or detail.get('internetMessageId')
        ),
        'recipients': coerce_retained_mail_text(detail.get('to')),
        'cc': coerce_retained_mail_text(detail.get('cc')),
        'is_self_copy': retained_self_copy_value(
            (account or {}).get('email'), detail, storage_folder
        ),
        'received_at': coerce_retained_mail_text(detail.get('date')),
        'received_at_sort': retained_mail_received_at_sort(detail.get('date')),
        'body': coerce_retained_mail_text(detail.get('body')),
        'body_type': coerce_retained_mail_text(detail.get('body_type')) or 'text',
        'attachments_json': json.dumps(attachments, ensure_ascii=False),
        'has_attachments': 1 if attachments or coerce_retained_mail_bool(detail.get('has_attachments')) else 0,
    }


def upsert_retained_normal_mail_detail(account: Dict[str, Any], folder: str,
                                       request_message_id: str, detail: Dict[str, Any],
                                       method: str, detail_source: str,
                                       id_mode: str = '', db=None) -> bool:
    database = db or get_db()
    normalized_id_mode = normalize_retained_detail_id_mode(method, detail_source, id_mode)
    row = build_retained_normal_mail_detail_row(
        account, folder, request_message_id, detail, normalized_id_mode, detail_source, db=database
    )
    if not row:
        return False

    row = absorb_retained_mail_identity_matches(database, account, row)
    database.execute(
        '''
        INSERT INTO retained_normal_mail_messages (
            account_id, folder, provider_message_id, id_mode,
            subject, sender, sender_email, internet_message_id,
            recipients, cc, received_at, received_at_sort,
            is_self_copy, has_attachments, body, body_type, attachments_json,
            body_cached, body_cached_at, last_synced_at, updated_at
        )
        VALUES (
            :account_id, :folder, :provider_message_id, :id_mode,
            :subject, :sender, :sender_email, :internet_message_id,
            :recipients, :cc, :received_at, :received_at_sort,
            :is_self_copy, :has_attachments, :body, :body_type, :attachments_json,
            1, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP
        )
        ON CONFLICT(account_id, folder, provider_message_id, id_mode)
        DO UPDATE SET
            subject = excluded.subject,
            sender = excluded.sender,
            sender_email = excluded.sender_email,
            internet_message_id = CASE
                WHEN TRIM(COALESCE(excluded.internet_message_id, '')) != '' THEN excluded.internet_message_id
                ELSE retained_normal_mail_messages.internet_message_id
            END,
            recipients = excluded.recipients,
            cc = excluded.cc,
            is_self_copy = CASE
                WHEN excluded.is_self_copy = 1 THEN 1
                ELSE retained_normal_mail_messages.is_self_copy
            END,
            received_at = excluded.received_at,
            received_at_sort = excluded.received_at_sort,
            has_attachments = excluded.has_attachments,
            body = excluded.body,
            body_type = excluded.body_type,
            attachments_json = excluded.attachments_json,
            body_cached = 1,
            body_cached_at = CURRENT_TIMESTAMP,
            last_synced_at = CURRENT_TIMESTAMP,
            updated_at = CURRENT_TIMESTAMP
        ''',
        row
    )
    database.commit()
    notify_account_unread_count_changed(row['account_id'])
    return True


def format_graph_email_detail(detail: Dict[str, Any], attachments: List[Dict[str, Any]]) -> Dict[str, Any]:
    return attach_preferred_reply_address(
        {
            'id': detail.get('id'),
            'internet_message_id': normalize_internet_message_id(detail.get('internetMessageId')),
            'subject': detail.get('subject', '无主题'),
            'from': detail.get('from', {}).get('emailAddress', {}).get('address', '未知'),
            'to': ', '.join([
                r.get('emailAddress', {}).get('address', '')
                for r in detail.get('toRecipients', [])
                if r.get('emailAddress', {}).get('address', '')
            ]),
            'cc': ', '.join([
                r.get('emailAddress', {}).get('address', '')
                for r in detail.get('ccRecipients', [])
                if r.get('emailAddress', {}).get('address', '')
            ]),
            'self_copy_header': graph_self_copy_header_value(detail),
            'date': detail.get('receivedDateTime', ''),
            'body': detail.get('body', {}).get('content', ''),
            'body_type': detail.get('body', {}).get('contentType', 'text'),
            'attachments': attachments,
            'has_attachments': bool(attachments or detail.get('hasAttachments')),
        },
        header_reply_to=detail.get('replyTo') or '',
    )

def build_retained_detail_success_response(account: Dict[str, Any], folder: str,
                                           message_id: str, email_detail: Dict[str, Any],
                                           method: str, detail_source: str,
                                           id_mode: str = '') -> Dict[str, Any]:
    if is_normal_mail_local_retention_enabled():
        upsert_retained_normal_mail_detail(
            account, folder, message_id, email_detail, method, detail_source, id_mode
        )
    return {'success': True, 'email': email_detail}


def fetch_imap_account_detail_response(account: Dict[str, Any], folder: str,
                                       message_id: str, method: str,
                                       id_mode: str, proxy_url: str) -> Dict[str, Any]:
    detail_result = get_email_detail_imap_generic_result(
        account['email'],
        account.get('imap_password', ''),
        account.get('imap_host', ''),
        account.get('imap_port', 993),
        message_id,
        folder,
        account.get('provider', 'custom'),
        proxy_url,
        id_mode or 'uid',
    )
    if detail_result.get('success'):
        return build_retained_detail_success_response(
            account, folder, message_id, detail_result.get('email', {}), method, 'imap', id_mode
        )
    return {'success': False, 'error': detail_result.get('error', '获取邮件详情失败')}


def fetch_graph_detail_response(account: Dict[str, Any], folder: str,
                                message_id: str, method: str, id_mode: str,
                                proxy_url: str, fallback_proxy_urls: List[str],
                                folder_scope: Optional[str] = None) -> Dict[str, Any]:
    if folder_scope:
        detail_result = get_email_detail_graph_result(
            account['client_id'], account['refresh_token'], message_id,
            proxy_url, fallback_proxy_urls, folder_scope=folder_scope,
        )
    else:
        detail_result = get_email_detail_graph_result(
            account['client_id'], account['refresh_token'], message_id, proxy_url, fallback_proxy_urls
        )
    if not detail_result.get('success'):
        return {
            'success': False,
            'error': detail_result.get('error') or build_error_payload(
                'EMAIL_DETAIL_FETCH_FAILED',
                '获取邮件详情失败',
                'GraphAPIError',
                502,
                '',
            ),
            'method': 'Graph API',
            'attempted': ['graph'],
        }

    detail = detail_result.get('detail') or {}
    attachments = []
    body_content = str(((detail.get('body') or {}) if isinstance(detail.get('body'), dict) else {}).get('content') or '')
    # Graph 对纯内联图片常返回 hasAttachments=false，但仍需拉取 /attachments 才能解析 cid:
    should_fetch_attachments = bool(detail.get('hasAttachments')) or ('cid:' in body_content.lower())
    if should_fetch_attachments:
        attachments = get_email_attachments_graph(
            account['client_id'], account['refresh_token'], message_id, proxy_url, fallback_proxy_urls
        ) or []
    email_detail = format_graph_email_detail(detail, attachments)
    return build_retained_detail_success_response(
        account, folder, message_id, email_detail, method, 'graph', id_mode
    )


def fetch_oauth_imap_detail_response(account: Dict[str, Any], folder: str,
                                     message_id: str, method: str, id_mode: str,
                                     proxy_url: str, fallback_proxy_urls: List[str]) -> Dict[str, Any]:
    requested_mode = str(id_mode or '').strip().lower()
    preferred_id_mode = requested_mode if requested_mode in {'uid', 'sequence'} else 'uid'
    detail_result = get_email_detail_imap_result(
        account['email'],
        account['client_id'],
        account['refresh_token'],
        message_id,
        folder,
        proxy_url,
        fallback_proxy_urls,
        preferred_id_mode,
    )
    if not detail_result.get('success'):
        return {
            'success': False,
            'error': detail_result.get('error') or build_error_payload(
                'EMAIL_DETAIL_FETCH_FAILED',
                '获取邮件详情失败',
                'IMAPFetchError',
                502,
                '',
            ),
            'method': 'IMAP (New)',
            'attempted': ['imap'],
        }
    return build_retained_detail_success_response(
        account, folder, message_id, detail_result.get('email') or {}, method, 'imap', id_mode
    )


def parse_non_negative_int(raw_value: Any, default: int, max_value: Optional[int] = None) -> int:
    try:
        value = int(raw_value)
    except (TypeError, ValueError):
        value = default
    value = max(0, value)
    return min(value, max_value) if max_value is not None else value


def is_local_retention_request() -> bool:
    source = str(request.args.get('source', '') or '').strip().lower()
    local_only = str(request.args.get('local_only', '') or '').strip().lower()
    return source == 'local' or local_only in {'1', 'true', 'yes', 'on'}


def is_prefer_local_detail_request() -> bool:
    source = str(request.args.get('source', '') or '').strip().lower()
    prefer_local = str(request.args.get('prefer_local', '') or '').strip().lower()
    return source == 'local' or prefer_local in {'1', 'true', 'yes', 'on'}


def retained_mail_row_to_list_item(row) -> Dict[str, Any]:
    item = {
        'id': row['provider_message_id'],
        'subject': row['subject'] or '无主题',
        'from': row['sender'] or '未知',
        'to': row['recipients'] or '',
        'cc': (row['cc'] or '') if 'cc' in row.keys() else '',
        'date': row['received_at'] or '',
        'is_read': coerce_mail_is_read(row['is_read']),
        'is_flagged': coerce_mail_is_flagged(row['is_flagged']) if 'is_flagged' in row.keys() else False,
        'is_self_copy': bool(row['is_self_copy']) if 'is_self_copy' in row.keys() else False,
        'has_attachments': bool(row['has_attachments']),
        'body_preview': row['body_preview'] or '',
        'folder': row['folder'] or 'inbox',
        'id_mode': row['id_mode'] or '',
    }
    if 'body' in row.keys() and row['body']:
        item['body'] = row['body']
    item['is_shopify_order'] = is_shopify_order(item)
    return item


def parse_retained_mail_attachments(raw_attachments: Any) -> List[Dict[str, Any]]:
    if not raw_attachments:
        return []
    try:
        attachments = json.loads(raw_attachments)
    except (TypeError, ValueError):
        return []
    if not isinstance(attachments, list):
        return []
    return [item for item in attachments if isinstance(item, dict)]


def retained_detail_has_incomplete_attachment_metadata(retained_detail: Dict[str, Any]) -> bool:
    email = (retained_detail or {}).get('email') or {}
    attachments = email.get('attachments')
    if bool(email.get('has_attachments')) and not (isinstance(attachments, list) and len(attachments) > 0):
        return True

    body = str(email.get('body') or '')
    if 'cid:' in body.lower() and (not isinstance(attachments, list) or len(attachments) == 0):
        # 正文引用了内联图片，但本地没有附件元数据，需要回源补齐
        return True
    return False


def retained_mail_row_to_detail_response(row) -> Dict[str, Any]:
    attachments = parse_retained_mail_attachments(row['attachments_json'])
    return {
        'success': True,
        'email': attach_preferred_reply_address({
            'id': row['provider_message_id'],
            'subject': row['subject'] or '无主题',
            'from': row['sender'] or '未知',
            'to': row['recipients'] or '',
            'cc': row['cc'] or '',
            'is_self_copy': bool(row['is_self_copy']) if 'is_self_copy' in row.keys() else False,
            'date': row['received_at'] or '',
            'body': row['body'] or '',
            'body_type': row['body_type'] or 'text',
            'attachments': attachments,
            'has_attachments': bool(row['has_attachments']),
            'folder': row['folder'] or 'inbox',
            'id_mode': row['id_mode'] or '',
        }),
        'method': 'Local Retention',
        'source': 'local_retention',
        'request_method': 'local',
        'local_retention': True,
    }


def fetch_retained_normal_mail_detail(account: Dict[str, Any], folder: str,
                                      message_id: str, id_mode: str = '') -> Optional[Dict[str, Any]]:
    account_id = int((account or {}).get('id') or 0)
    provider_message_id = str(message_id or '').strip()
    if not account_id or not provider_message_id:
        return None

    folder_name = normalize_folder_name(folder)
    requested_id_mode = str(id_mode or '').strip().lower()
    params: List[Any] = [account_id, provider_message_id]
    folder_filter = ''
    id_mode_filter = ''
    if folder_name != 'all':
        folder_filter = 'AND folder = ?'
        params.append(folder_name)
    if requested_id_mode:
        id_mode_filter = 'AND id_mode = ?'
        params.append(requested_id_mode)

    row = get_db().execute(
        f'''
        SELECT provider_message_id, id_mode, folder, subject, sender,
               recipients, cc, received_at, body, body_type,
               attachments_json, has_attachments, is_self_copy
        FROM retained_normal_mail_messages
        WHERE account_id = ?
          AND provider_message_id = ?
          AND body_cached = 1
          {folder_filter}
          {id_mode_filter}
        ORDER BY COALESCE(body_cached_at, updated_at, created_at) DESC, id DESC
        LIMIT 1
        ''',
        params
    ).fetchone()
    if not row:
        return None
    return retained_mail_row_to_detail_response(row)


def normalize_body_retention_items(raw_items: Any, fallback_folder: str,
                                   fallback_method: str) -> List[Dict[str, str]]:
    items: List[Dict[str, str]] = []
    for raw_item in raw_items or []:
        if isinstance(raw_item, dict):
            message_id = str(raw_item.get('id') or raw_item.get('message_id') or '').strip()
            folder = normalize_folder_name(raw_item.get('folder', fallback_folder))
            id_mode = str(raw_item.get('id_mode') or '').strip().lower()
            method = str(raw_item.get('method') or fallback_method or 'graph').strip().lower()
        else:
            message_id = str(raw_item or '').strip()
            folder = normalize_folder_name(fallback_folder)
            id_mode = ''
            method = str(fallback_method or 'graph').strip().lower()
        if message_id:
            items.append({'id': message_id, 'folder': folder, 'id_mode': id_mode, 'method': method})
    return items


def find_retained_body_cache_row(account_id: int, item: Dict[str, str], db=None):
    message_id = str(item.get('id') or '').strip()
    if not account_id or not message_id:
        return None

    folder = normalize_folder_name(item.get('folder', 'inbox'))
    id_mode = str(item.get('id_mode') or '').strip().lower()
    filters = ['account_id = ?', 'provider_message_id = ?']
    params: List[Any] = [account_id, message_id]
    if folder != 'all':
        filters.append('folder = ?')
        params.append(folder)
    if id_mode:
        filters.append('id_mode = ?')
        params.append(id_mode)
    return (db or get_db()).execute(
        f'''
        SELECT folder, provider_message_id, id_mode, body_cached
        FROM retained_normal_mail_messages
        WHERE {' AND '.join(filters)}
        ORDER BY body_cached DESC, COALESCE(updated_at, created_at) DESC, id DESC
        LIMIT 1
        ''',
        params
    ).fetchone()


def retained_body_fetch_item(item: Dict[str, str], cache_row) -> Dict[str, str]:
    if not cache_row:
        return item
    fetch_item = dict(item)
    fetch_item['folder'] = str(cache_row['folder'] or fetch_item.get('folder') or 'inbox')
    fetch_item['id_mode'] = str(cache_row['id_mode'] or fetch_item.get('id_mode') or '').strip().lower()
    return fetch_item


def retained_body_fetch_method(account: Dict[str, Any], item: Dict[str, str]) -> str:
    if account.get('account_type') == 'imap':
        return 'imap'
    id_mode = str(item.get('id_mode') or '').strip().lower()
    if id_mode == 'graph':
        return 'graph'
    if id_mode in {'uid', 'sequence'}:
        return 'imap'
    method = str(item.get('method') or 'graph').strip().lower()
    return 'graph' if method == 'graph' else 'imap'


def fetch_retained_body_response(account: Dict[str, Any], item: Dict[str, str],
                                 proxy_url: str, fallback_proxy_urls: List[str]) -> Dict[str, Any]:
    method = retained_body_fetch_method(account, item)
    message_id = item['id']
    folder = normalize_folder_name(item.get('folder', 'inbox'))
    id_mode = str(item.get('id_mode') or '').strip().lower()
    if account.get('account_type') == 'imap':
        return fetch_imap_account_detail_response(account, folder, message_id, method, id_mode, proxy_url)
    if method == 'graph':
        return fetch_graph_detail_response(
            account, folder, message_id, method, id_mode, proxy_url, fallback_proxy_urls
        )
    return fetch_oauth_imap_detail_response(
        account, folder, message_id, method, id_mode, proxy_url, fallback_proxy_urls
    )


def retain_normal_mail_bodies(account: Dict[str, Any], items: List[Dict[str, str]]) -> Dict[str, Any]:
    db = get_db()
    account_id = int(account.get('id') or 0)
    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)
    cached_count = skipped_count = failed_count = fetched_count = 0
    results: List[Dict[str, Any]] = []
    errors: List[Dict[str, str]] = []

    for item in items:
        cache_row = find_retained_body_cache_row(account_id, item, db=db)
        if cache_row and int(cache_row['body_cached'] or 0) == 1:
            skipped_count += 1
            results.append({'id': item['id'], 'status': 'skipped', 'reason': 'body_cached'})
            continue
        if fetched_count >= RETAINED_MAIL_BODY_FETCH_LIMIT:
            skipped_count += 1
            results.append({'id': item['id'], 'status': 'skipped', 'reason': 'fetch_limit'})
            continue
        fetch_item = retained_body_fetch_item(item, cache_row)
        fetched_count += 1
        try:
            response = fetch_retained_body_response(account, fetch_item, proxy_url, fallback_proxy_urls)
        except Exception as exc:
            response = {'success': False, 'error': str(exc)}
        if response.get('success'):
            cached_count += 1
            results.append({'id': item['id'], 'status': 'cached'})
            continue
        failed_count += 1
        error_obj = response.get('error')
        if isinstance(error_obj, dict):
            error = str(error_obj.get('message') or '获取邮件详情失败')
        else:
            error = str(error_obj or '获取邮件详情失败')
        errors.append({'id': item['id'], 'error': error})
        results.append({'id': item['id'], 'status': 'failed', 'error': error})

    return {
        'success': failed_count == 0,
        'cached_count': cached_count,
        'skipped_count': skipped_count,
        'failed_count': failed_count,
        'limit': RETAINED_MAIL_BODY_FETCH_LIMIT,
        'results': results,
        'errors': errors,
    }


def email_matches_local_retention_filters(item: Dict[str, Any], subject_contains: str = '',
                                          from_contains: str = '', keyword: str = '') -> bool:
    subject = str(item.get('subject', '') or '')
    sender = str(item.get('from', '') or '')
    recipient = str(item.get('to', '') or '')
    preview = str(item.get('body_preview', '') or '')
    body = strip_html_content(str(item.get('body', '') or ''))
    if subject_contains and subject_contains not in subject.lower():
        return False
    if from_contains and from_contains not in sender.lower():
        return False
    if not keyword:
        return True
    return keyword in '\n'.join([subject, sender, recipient, preview, body]).lower()


def retained_mail_like_param(value: str) -> str:
    return f'%{escape_sql_like_literal(str(value or "").lower())}%'


def register_retained_mail_sql_functions(db) -> None:
    db.create_function(
        'retained_mail_strip_html',
        1,
        lambda value: strip_html_content(str(value or ''))
    )


def build_retained_mail_filter_sql(subject_contains: str = '',
                                   from_contains: str = '',
                                   keyword: str = '') -> tuple[str, List[Any]]:
    clauses = []
    params: List[Any] = []
    if subject_contains:
        clauses.append("LOWER(COALESCE(subject, '')) LIKE ? ESCAPE '\\'")
        params.append(retained_mail_like_param(subject_contains))
    if from_contains:
        clauses.append("LOWER(COALESCE(sender, '')) LIKE ? ESCAPE '\\'")
        params.append(retained_mail_like_param(from_contains))
    if keyword:
        keyword_param = retained_mail_like_param(keyword)
        clauses.append(
            """(
                LOWER(COALESCE(subject, '')) LIKE ? ESCAPE '\\'
                OR LOWER(COALESCE(sender, '')) LIKE ? ESCAPE '\\'
                OR LOWER(COALESCE(recipients, '')) LIKE ? ESCAPE '\\'
                OR LOWER(COALESCE(body_preview, '')) LIKE ? ESCAPE '\\'
                OR LOWER(retained_mail_strip_html(COALESCE(body, ''))) LIKE ? ESCAPE '\\'
            )"""
        )
        params.extend([keyword_param, keyword_param, keyword_param, keyword_param, keyword_param])
    if not clauses:
        return '', []
    return 'AND ' + ' AND '.join(clauses), params


def attach_email_notes_to_result(result: Dict[str, Any], account: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    if not isinstance(result, dict) or not result.get('success'):
        return result
    account_id = int((account or {}).get('id') or 0)
    default_folder = str(result.get('folder') or 'inbox')
    default_account_email = (account or {}).get('email') or ''
    emails = result.get('emails')
    email = result.get('email')
    try:
        if isinstance(emails, list) and emails:
            attach_notes_to_email_items(
                get_db(),
                emails,
                default_account_id=account_id,
                default_folder=default_folder,
                default_account_email=default_account_email,
            )
        if isinstance(email, dict):
            attach_notes_to_email_items(
                get_db(),
                [email],
                default_account_id=account_id,
                default_folder=str(email.get('folder') or default_folder),
                default_account_email=default_account_email,
            )
    except Exception:
        pass
    try:
        annotate_self_copy_items(
            default_account_email,
            emails if isinstance(emails, list) else [],
            default_folder=default_folder,
        )
        if isinstance(email, dict):
            annotate_self_copy_items(
                default_account_email,
                [email],
                default_folder=str(email.get('folder') or default_folder),
            )
    except Exception:
        pass
    try:
        from outlook_web.ai.draft_flags import attach_ai_draft_flags_to_email_items
        if isinstance(emails, list) and emails:
            attach_ai_draft_flags_to_email_items(
                get_db(),
                emails,
                default_account_email=default_account_email,
            )
        if isinstance(email, dict):
            attach_ai_draft_flags_to_email_items(
                get_db(),
                [email],
                default_account_email=default_account_email,
            )
    except Exception:
        pass
    return result


def fetch_retained_normal_mail_list(account: Dict[str, Any], folder: str,
                                    skip: int, top: int,
                                    include_body: bool = False,
                                    subject_contains: str = '',
                                    from_contains: str = '',
                                    keyword: str = '',
                                    status: str = 'all') -> Dict[str, Any]:
    folder_name = normalize_folder_name(folder)
    if folder_name not in VALID_MAIL_FOLDERS and not is_custom_mail_folder_storage_key(folder_name):
        return {
            'success': False,
            'error': f'folder 参数无效，支持: {", ".join(sorted(VALID_MAIL_FOLDERS))} 或 graph:/imap: 自定义键'
        }

    params: List[Any] = [int(account['id'])]
    folder_filter = ''
    if folder_name != 'all':
        folder_filter = 'AND folder = ?'
        params.append(folder_name)
    status_name = normalize_mail_status_filter(status)
    status_filter = build_retained_mail_status_sql(status_name)

    channel = get_account_authorization_type(account)
    if channel == 'imap':
        mode_rank_sql = "CASE id_mode WHEN 'uid' THEN 0 WHEN 'sequence' THEN 1 WHEN 'graph' THEN 2 ELSE 3 END"
    else:
        mode_rank_sql = "CASE id_mode WHEN 'graph' THEN 0 WHEN 'uid' THEN 1 WHEN 'sequence' THEN 2 ELSE 3 END"
    dedupe_partition = '''
        retained_mail_identity_key(
            COALESCE(internet_message_id, ''),
            COALESCE(subject, ''),
            COALESCE(sender_email, ''),
            COALESCE(sender, ''),
            COALESCE(received_at_sort, 0),
            COALESCE(folder, ''),
            COALESCE(provider_message_id, ''),
            COALESCE(id_mode, '')
        )
    '''
    dedupe_order = f'''
        {mode_rank_sql},
        COALESCE(last_synced_at, '') DESC,
        CASE WHEN folder = 'inbox' THEN 0 WHEN folder = 'junkemail' THEN 1 ELSE 2 END,
        CASE WHEN body_cached = 1 THEN 0 ELSE 1 END,
        id DESC
    '''
    db = get_db()
    register_retained_mail_identity_sql(db)
    if keyword:
        register_retained_mail_sql_functions(db)
    filter_sql, filter_params = build_retained_mail_filter_sql(
        subject_contains, from_contains, keyword
    )
    cte_sql = f'''
        WITH ranked_retained AS (
            SELECT provider_message_id, subject, sender, recipients, cc, received_at,
                   is_read, is_flagged, is_self_copy, has_attachments, body_preview, body, folder, id_mode,
                   received_at_sort, id,
                   ROW_NUMBER() OVER (
                       PARTITION BY {dedupe_partition}
                       ORDER BY {dedupe_order}
                   ) AS retained_rank
            FROM retained_normal_mail_messages
            WHERE account_id = ? AND list_cached = 1 {folder_filter} {status_filter}
        ),
        filtered_retained AS (
            SELECT *
            FROM ranked_retained
            WHERE retained_rank = 1 {filter_sql}
        )
    '''
    total_row = db.execute(
        cte_sql + '''
        SELECT COUNT(*) AS count
        FROM filtered_retained
        ''',
        params + filter_params
    ).fetchone()
    total_count = int(total_row['count'] if total_row else 0)

    body_column = ', body' if include_body else ''
    rows = db.execute(
        cte_sql + f'''
        SELECT provider_message_id, subject, sender, recipients, cc, received_at,
               is_read, is_flagged, is_self_copy, has_attachments, body_preview{body_column}, folder, id_mode
        FROM filtered_retained
        ORDER BY received_at_sort DESC, id DESC
        LIMIT ? OFFSET ?
        ''',
        params + filter_params + [top + 1, skip]
    ).fetchall()

    emails = [retained_mail_row_to_list_item(row) for row in rows[:top]]
    if keyword:
        for item in emails:
            item['keyword_hit'] = True
    return attach_email_notes_to_result({
        'success': True,
        'emails': emails,
        'has_more': len(rows) > top or total_count > skip + len(emails),
        'count': total_count,
        'method': 'Local Retention',
        'source': 'local_retention',
        'request_method': 'local',
        'local_retention': True,
        'folder': folder_name,
        'status': status_name,
    }, account)


def format_graph_email_item(item: Dict[str, Any], folder: str) -> Dict[str, Any]:
    body, body_type = coerce_email_list_body(item)
    formatted = {
        'id': item.get('id'),
        'internet_message_id': normalize_internet_message_id(item.get('internetMessageId')),
        'subject': item.get('subject', '无主题'),
        'from': item.get('from', {}).get('emailAddress', {}).get('address', '未知'),
        'to': ', '.join([
            recipient.get('emailAddress', {}).get('address', '')
            for recipient in (item.get('toRecipients') or [])
            if recipient.get('emailAddress', {}).get('address', '')
        ]),
        'cc': ', '.join([
            recipient.get('emailAddress', {}).get('address', '')
            for recipient in (item.get('ccRecipients') or [])
            if recipient.get('emailAddress', {}).get('address', '')
        ]),
        'date': item.get('receivedDateTime', ''),
        'is_read': item.get('isRead', False),
        'is_flagged': coerce_graph_is_flagged(item.get('flag')),
        'has_attachments': item.get('hasAttachments', False),
        'body_preview': item.get('bodyPreview', ''),
        'folder': folder,
        'id_mode': 'graph',
    }
    if body:
        formatted['body'] = body
        formatted['body_type'] = body_type
    return normalize_email_list_item(formatted, folder)


def format_email_items(items: List[Dict[str, Any]], folder: str) -> List[Dict[str, Any]]:
    return [normalize_email_list_item(item, folder) for item in items]


def is_transport_error_payload(error_payload: Any) -> bool:
    if not isinstance(error_payload, dict):
        return False
    if error_payload.get('category') == 'proxy':
        return True
    error_type = str(error_payload.get('type') or '').strip()
    return error_type in {
        'ProxyError',
        'ConnectionError',
        'ConnectTimeout',
        'ReadTimeout',
        'Timeout',
    }


_PROTOCOL_ERROR_DETAIL_KEYS = (
    'graph',
    'imap_new',
    'imap_old',
    'imap_generic',
    'browser',
)


def build_folder_failure_detail(result: Any) -> Any:
    """把单文件夹失败结果整理成前端可展示的结构化错误。

    folder=all 合并时若只透传 result['error'] 字符串，会丢掉 graph/imap 细节，
    导致弹窗只剩「无法获取邮件，所有方式均失败」且 code/type/status 全为 -。
    """
    if not isinstance(result, dict):
        return result

    top_error = result.get('error')
    protocol_details = result.get('details')
    if not isinstance(protocol_details, dict) or not protocol_details:
        return top_error

    primary = None
    for key in _PROTOCOL_ERROR_DETAIL_KEYS:
        if protocol_details.get(key) is not None:
            primary = protocol_details[key]
            break
    if primary is None:
        primary = next(iter(protocol_details.values()), None)

    if isinstance(top_error, dict):
        payload = dict(top_error)
        existing_details = payload.get('details')
        if not existing_details:
            payload['details'] = protocol_details
        elif isinstance(existing_details, str):
            text = existing_details.strip()
            parsed = None
            if text.startswith('{') or text.startswith('['):
                try:
                    parsed = json.loads(text)
                except Exception:
                    parsed = None
            if not isinstance(parsed, dict) or not parsed:
                payload['details'] = {
                    'summary': existing_details,
                    'methods': protocol_details,
                }
        return payload

    if isinstance(primary, dict):
        primary_message = str(primary.get('message') or '').strip()
        fallback_message = top_error if isinstance(top_error, str) and top_error.strip() else ''
        message = primary_message or fallback_message or '无法获取邮件，所有方式均失败'
        payload = {
            'code': primary.get('code') or 'EMAIL_FETCH_FAILED',
            'message': message,
            'type': primary.get('type') or 'EmailFetchError',
            'status': primary.get('status') if primary.get('status') is not None else 500,
            'details': protocol_details,
            'trace_id': primary.get('trace_id') or '-',
            'category': primary.get('category') or 'mail',
        }
        if primary.get('reason_code'):
            payload['reason_code'] = primary.get('reason_code')
        return payload

    message = top_error if isinstance(top_error, str) and top_error.strip() else '无法获取邮件，所有方式均失败'
    return {
        'code': 'EMAIL_FETCH_FAILED',
        'message': message,
        'type': 'EmailFetchError',
        'status': 500,
        'details': protocol_details,
        'trace_id': '-',
        'category': 'mail',
    }


def merge_folder_results(results: Dict[str, Dict[str, Any]], skip: int, top: int, *,
                         moved_inbox_items=()) -> Dict[str, Any]:
    successful = {folder: result for folder, result in results.items() if result.get('success')}
    if not successful:
        details = {
            folder: build_folder_failure_detail(result)
            for folder, result in results.items()
        }
        return {
            'success': False,
            'error': '无法获取邮件，所有方式均失败',
            'details': details
        }

    merged = list(moved_inbox_items)
    methods = []
    has_more = False
    partial_errors = {}
    folder_summaries = {}
    for folder, result in results.items():
        folder_summary = {
            'success': bool(result.get('success')),
            'fetched_count': len(result.get('emails', [])) if result.get('success') else 0,
            'has_more': bool(result.get('has_more')) if result.get('success') else False,
        }
        request_method = str(result.get('request_method') or '').strip().lower()
        if request_method in {'graph', 'imap'}:
            folder_summary['request_method'] = request_method
        if result.get('method'):
            folder_summary['method'] = result['method']
        if not result.get('success') and result.get('error') is not None:
            folder_summary['error'] = build_folder_failure_detail(result)
        folder_summaries[folder] = folder_summary

        if result.get('success'):
            merged.extend(result.get('emails', []))
            if result.get('method'):
                methods.append(result['method'])
            has_more = has_more or bool(result.get('has_more'))
        else:
            partial_errors[folder] = build_folder_failure_detail(result)

    merged.sort(key=lambda item: parse_email_datetime(item.get('date')) or datetime.min, reverse=True)
    sliced = merged[skip:skip + top]

    unique_methods = []
    for method in methods:
        if method and method not in unique_methods:
            unique_methods.append(method)

    response = {
        'success': True,
        'emails': sliced,
        'method': ' / '.join(unique_methods) if unique_methods else '',
        'has_more': has_more or len(merged) > skip + top,
        'folder_summaries': folder_summaries,
    }
    if partial_errors:
        response['partial'] = True
        response['details'] = partial_errors
    return response


def get_outlook_mail_channel_order(account: Dict[str, Any]) -> tuple[str, ...]:
    """返回 Outlook OAuth 邮件获取的首选/回退通道顺序。"""
    return ('imap', 'graph') if get_account_authorization_type(account) == 'imap' else ('graph', 'imap')


def record_outlook_mail_channel(account: Dict[str, Any], channel: str) -> None:
    """记录实际成功的 Outlook OAuth 邮件通道；写库失败不影响取信结果。"""
    if account.get('_disable_authorization_type_record'):
        return
    try:
        record_account_authorization_type(account, channel)
    except Exception:
        pass


def fetch_account_folder_emails(account: Dict[str, Any], folder: str, skip: int, top: int,
                                proxy_url: str = '', fallback_proxy_urls: List[str] = None,
                                folder_id: str = None, mailbox: str = None) -> Dict[str, Any]:
    explicit_folder_id = str(folder_id or '').strip()
    explicit_mailbox = str(mailbox or '').strip()
    if explicit_folder_id and explicit_mailbox:
        return {
            'success': False,
            'error': 'folder_id 与 mailbox 不能同时使用',
        }

    if explicit_folder_id:
        storage_folder = build_graph_folder_storage_key(explicit_folder_id)
        folder_name = 'inbox'
    elif explicit_mailbox:
        storage_folder = build_imap_folder_storage_key(explicit_mailbox)
        folder_name = 'inbox'
    else:
        folder_name = normalize_folder_name(folder)
        if is_custom_mail_folder_storage_key(folder_name):
            if folder_name.startswith('graph:'):
                explicit_folder_id = folder_name[6:]
                storage_folder = folder_name
                folder_name = 'inbox'
            else:
                explicit_mailbox = folder_name[5:]
                storage_folder = folder_name
                folder_name = 'inbox'
        else:
            if folder_name not in VALID_MAIL_FOLDERS or folder_name == 'all':
                return {
                    'success': False,
                    'error': f'folder 参数无效，支持: {", ".join(sorted(VALID_MAIL_FOLDERS))}'
                }
            storage_folder = folder_name

    storage_folder = canonical_mail_folder_storage_key(
        account,
        storage_folder,
        folder_id=explicit_folder_id,
        mailbox=explicit_mailbox,
    )

    if account.get('account_type') == 'imap':
        if explicit_folder_id:
            return {
                'success': False,
                'error': 'IMAP 账号不支持 folder_id，请使用 mailbox',
            }
        result = get_emails_imap_generic(
            account['email'],
            account.get('imap_password', ''),
            account.get('imap_host', ''),
            account.get('imap_port', 993),
            folder_name,
            account.get('provider', 'custom'),
            skip,
            top,
            proxy_url,
            mailbox=explicit_mailbox or None,
        )
        if result.get('success'):
            emails = format_email_items(result.get('emails', []), storage_folder)
            for item in emails:
                item['folder'] = storage_folder
                if explicit_mailbox:
                    item['mailbox'] = explicit_mailbox
            settle_fetched_self_copies(account, emails, storage_folder)
            return {
                'success': True,
                'emails': emails,
                'method': result.get('method', 'IMAP (Generic)'),
                'has_more': bool(result.get('has_more')),
                'request_method': 'imap',
                'folder': storage_folder,
                'mailbox': explicit_mailbox or None,
            }
        return {
            'success': False,
            'error': result.get('error', '获取邮件失败'),
            'details': {'imap_generic': result.get('error')}
        }

    all_errors = {}
    channel_order = get_outlook_mail_channel_order(account)
    if explicit_mailbox:
        channel_order = ('imap',)
    elif explicit_folder_id:
        channel_order = ('graph',)

    def try_graph() -> Optional[Dict[str, Any]]:
        if explicit_mailbox:
            all_errors['graph'] = 'mailbox 参数仅走 IMAP 路径'
            return None
        graph_result = get_emails_graph(
            account['client_id'],
            account['refresh_token'],
            folder_name,
            skip,
            top,
            proxy_url,
            fallback_proxy_urls,
            folder_id=explicit_folder_id or None,
        )
        if graph_result.get('success'):
            record_outlook_mail_channel(account, 'graph')
            emails = [
                format_graph_email_item(item, storage_folder)
                for item in graph_result.get('emails', [])
            ]
            for item in emails:
                item['folder'] = storage_folder
                if explicit_folder_id:
                    item['folder_id'] = explicit_folder_id
            settle_fetched_self_copies(account, emails, storage_folder)
            return {
                'success': True,
                'emails': emails,
                'method': 'Graph API',
                'has_more': len(graph_result.get('emails', [])) >= top,
                'request_method': 'graph',
                'folder': storage_folder,
                'folder_id': explicit_folder_id or None,
            }

        graph_error = graph_result.get('error')
        all_errors['graph'] = graph_error
        if is_transport_error_payload(graph_error):
            connection_error_message = (
                graph_error.get('message')
                if isinstance(graph_error, dict) and graph_error.get('message')
                else '网络连接失败：无法连接 Microsoft 服务，请检查服务器网络、DNS 和代理设置'
            )
            return {
                'success': False,
                '_stop_fallback': True,
                'error': connection_error_message,
                'details': all_errors,
            }
        return None

    def try_imap() -> Optional[Dict[str, Any]]:
        if explicit_folder_id:
            all_errors['imap'] = 'folder_id 参数仅走 Graph 路径'
            return None
        for server, label in ((IMAP_SERVER_NEW, 'IMAP (New)'), (IMAP_SERVER_OLD, 'IMAP (Old)')):
            imap_result = get_emails_imap_with_server(
                account['email'],
                account['client_id'],
                account['refresh_token'],
                folder_name,
                skip,
                top,
                server,
                proxy_url,
                fallback_proxy_urls,
                mailbox=explicit_mailbox or None,
            )
            if imap_result.get('success'):
                record_outlook_mail_channel(account, 'imap')
                emails = format_email_items(imap_result.get('emails', []), storage_folder)
                for item in emails:
                    item['folder'] = storage_folder
                    if explicit_mailbox:
                        item['mailbox'] = explicit_mailbox
                settle_fetched_self_copies(account, emails, storage_folder)
                return {
                    'success': True,
                    'emails': emails,
                    'method': label,
                    'has_more': bool(imap_result.get('has_more')),
                    'request_method': 'imap',
                    'folder': storage_folder,
                    'mailbox': explicit_mailbox or None,
                }
            all_errors['imap_new' if server == IMAP_SERVER_NEW else 'imap_old'] = imap_result.get('error')
        return None

    for channel in channel_order:
        result = try_graph() if channel == 'graph' else try_imap()
        if result:
            if result.pop('_stop_fallback', False):
                return result
            return result

    return {
        'success': False,
        'error': '无法获取邮件，所有方式均失败',
        'details': all_errors
    }


def fetch_account_emails(account: Dict[str, Any], folder: str, skip: int, top: int,
                         folder_id: str = None, mailbox: str = None, progress=None,
                         move_trusted_junk: bool = False) -> Dict[str, Any]:
    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)
    explicit_folder_id = str(folder_id or '').strip()
    explicit_mailbox = str(mailbox or '').strip()
    def fetch_folder(folder_job, *args, **kwargs):
        if progress:
            progress.start_unit(folder_job)
        try:
            result = fetch_account_folder_emails(account, folder_job, *args, **kwargs)
        except Exception:
            if progress:
                progress.finish_unit(folder_job, {'success': False})
            raise
        if progress:
            progress.finish_unit(folder_job, result)
        return result

    if explicit_folder_id or explicit_mailbox or is_custom_mail_folder_storage_key(folder):
        return attach_email_notes_to_result(
            fetch_folder(
                folder,
                skip,
                top,
                proxy_url,
                fallback_proxy_urls,
                folder_id=explicit_folder_id or None,
                mailbox=explicit_mailbox or None,
            ),
            account,
        )

    folder_name = normalize_folder_name(folder)
    if folder_name not in VALID_MAIL_FOLDERS:
        return {
            'success': False,
            'error': f'folder 参数无效，支持: {", ".join(sorted(VALID_MAIL_FOLDERS))}'
        }

    trusted_senders = set()
    if move_trusted_junk and top > 0 and (
        folder_name in {'all', 'junkemail'} or (folder_name == 'inbox' and skip == 0)
    ):
        trusted_senders = set(list_account_trusted_senders(account.get('id')))

    def reconcile_junk(result, refill=True):
        if not trusted_senders:
            return result, []
        try:
            moved, inbox_items = move_trusted_junk_emails(
                account, result, trusted_senders, proxy_url, fallback_proxy_urls
            )
        except Exception as exc:
            app.logger.warning('Trusted junk move failed for account %s (%s)', account.get('id'), type(exc).__name__)
            return result, []
        if not moved:
            return result, []

        emails = [item for item in result['emails'] if str(item['id']) not in moved]
        result = {**result, 'emails': emails, 'trusted_junk_moved': len(moved)}
        if refill and result.get('has_more'):
            # Moving messages shifts the server's junk offsets. Read the same page
            # again so the next page won't skip messages that shifted forward.
            try:
                fresh = fetch_account_folder_emails(account, 'junkemail', skip, top, proxy_url, fallback_proxy_urls)
                if fresh.get('success'):
                    fresh_emails = [item for item in fresh['emails'] if str(item['id']) not in moved]
                    result = {**fresh, 'emails': fresh_emails, 'trusted_junk_moved': len(moved)}
            except Exception as exc:
                app.logger.warning('Junk refresh after move failed for account %s (%s)', account.get('id'), type(exc).__name__)
        return result, inbox_items

    if folder_name == 'all':
        merged_top = max(1, min(100, top * 2))
        folder_jobs = ('inbox', 'junkemail')
        results = {}
        executor = ThreadPoolExecutor(max_workers=len(folder_jobs), thread_name_prefix='mail-folder-fetch')
        account['_disable_authorization_type_record'] = True
        future_map = {
            folder_job: executor.submit(
                fetch_folder,
                folder_job,
                skip,
                top,
                proxy_url,
                fallback_proxy_urls,
            )
            for folder_job in folder_jobs
        }
        mail_fetch_timeout_seconds = get_mail_fetch_timeout_seconds()
        try:
            done, not_done = wait(future_map.values(), timeout=mail_fetch_timeout_seconds)
            for folder_job, future in future_map.items():
                if future in done:
                    try:
                        results[folder_job] = future.result()
                    except Exception as exc:
                        results[folder_job] = {
                            'success': False,
                            'error': build_error_payload(
                                'EMAIL_FETCH_FAILED',
                                '获取邮件失败，请检查账号配置',
                                type(exc).__name__,
                                500,
                                str(exc)
                            )
                        }
                    continue

                future.cancel()
                results[folder_job] = {
                    'success': False,
                    'error': build_error_payload(
                        'EMAIL_FETCH_TIMEOUT',
                        '获取邮件超时，请稍后重试',
                        'TimeoutError',
                        504,
                        f'folder={folder_job}, timeout={mail_fetch_timeout_seconds}s'
                    )
                }
                if progress:
                    progress.finish_unit(folder_job, results[folder_job])
        finally:
            account.pop('_disable_authorization_type_record', None)
            executor.shutdown(wait=False, cancel_futures=True)

        successful = [result for result in results.values() if result.get('success')]
        channels = {
            str(result.get('request_method') or '').strip().lower()
            for result in successful
            if str(result.get('request_method') or '').strip().lower() in {'graph', 'imap'}
        }
        if (
            account.get('account_type') != 'imap'
            and len(successful) == len(folder_jobs)
            and len(channels) == 1
        ):
            record_outlook_mail_channel(account, next(iter(channels)))

        junk_result, inbox_items = reconcile_junk(results['junkemail'])
        moved_count = junk_result.get('trusted_junk_moved', 0)
        if inbox_items:
            existing_ids = {(item.get('id_mode'), item.get('id')) for item in results['inbox'].get('emails', [])}
            inbox_items = [item for item in inbox_items if (item.get('id_mode'), item.get('id')) not in existing_ids]
        results['junkemail'] = junk_result
        result = merge_folder_results(results, 0, merged_top, moved_inbox_items=inbox_items)
    elif folder_name == 'junkemail':
        result, inbox_items = reconcile_junk(fetch_folder(folder_name, skip, top, proxy_url, fallback_proxy_urls))
        moved_count = result.get('trusted_junk_moved', 0)
        if inbox_items and is_normal_mail_local_retention_enabled():
            upsert_retained_normal_mail_list_items(account, 'inbox', inbox_items)
    else:
        moved_count = 0
        if trusted_senders:
            # A refresh limited to the inbox should still rescue newly filtered mail.
            try:
                junk = fetch_account_folder_emails(account, 'junkemail', 0, top, proxy_url, fallback_proxy_urls)
                junk, _ = reconcile_junk(junk, refill=False)
                moved_count = junk.get('trusted_junk_moved', 0)
            except Exception as exc:
                app.logger.warning('Trusted junk lookup failed for account %s (%s)', account.get('id'), type(exc).__name__)
        result = fetch_folder(folder_name, skip, top, proxy_url, fallback_proxy_urls)
    if moved_count:
        result['trusted_junk_moved'] = moved_count
    return attach_email_notes_to_result(result, account)


AGGREGATED_INBOX_MAX_ACCOUNTS = 50
AGGREGATED_INBOX_MAX_WORKERS = 10
AGGREGATED_INBOX_FOLDERS = {'all', 'inbox', 'junkemail'}


def annotate_aggregated_email_item(email_item: Dict[str, Any], account: Dict[str, Any]) -> Dict[str, Any]:
    annotated = dict(email_item or {})
    annotated['account_id'] = account.get('id')
    annotated['account_email'] = account.get('email')
    annotated['account_type'] = account.get('account_type') or 'outlook'
    annotated['provider'] = account.get('provider') or ''
    annotated['account_remark'] = str(account.get('remark') or '').strip()
    return annotated


def merge_aggregated_account_results(
    account_results: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """合并多账号邮件列表。skip/top 由各账号自身拉取决定，此处只做合并排序。"""
    successful = [item for item in account_results if item.get('success')]
    if not successful:
        account_errors = [
            {
                'account_id': item.get('account_id'),
                'account_email': item.get('account_email'),
                'error': item.get('error'),
            }
            for item in account_results
            if not item.get('success')
        ]
        details_by_account = {}
        for item in account_errors:
            key = str(item.get('account_email') or item.get('account_id') or 'account')
            details_by_account[key] = item.get('error') or '获取邮件失败'
        return {
            'success': False,
            'error': build_error_payload(
                'EMAIL_FETCH_FAILED',
                '无法获取聚合邮件，所有账号均失败',
                'AggregatedFetchError',
                502,
                'all accounts failed',
            ),
            'account_errors': account_errors,
            'details': details_by_account,
            'emails': [],
            'has_more': False,
        }

    merged = []
    methods = []
    has_more = False
    account_errors = []
    account_summaries = []
    total_count = 0
    has_total_count = False

    for item in account_results:
        summary = {
            'account_id': item.get('account_id'),
            'account_email': item.get('account_email'),
            'success': bool(item.get('success')),
            'fetched_count': len(item.get('emails', [])) if item.get('success') else 0,
            'has_more': bool(item.get('has_more')) if item.get('success') else False,
        }
        if item.get('count') is not None:
            summary['count'] = int(item.get('count') or 0)
            has_total_count = True
            total_count += int(item.get('count') or 0)
        if item.get('method'):
            summary['method'] = item.get('method')
        if item.get('trusted_junk_moved'):
            summary['trusted_junk_moved'] = item['trusted_junk_moved']
        if item.get('partial'):
            summary['partial'] = True
            account_errors.append({
                'account_id': item.get('account_id'),
                'account_email': item.get('account_email'),
                'error': {'message': '部分文件夹获取失败', 'details': item.get('details') or {}},
            })
        if not item.get('success'):
            summary['error'] = item.get('error')
            account_errors.append({
                'account_id': item.get('account_id'),
                'account_email': item.get('account_email'),
                'error': item.get('error'),
            })
        account_summaries.append(summary)

        if not item.get('success'):
            continue

        merged.extend(item.get('emails') or [])
        if item.get('method'):
            methods.append(item['method'])
        has_more = has_more or bool(item.get('has_more'))

    merged.sort(
        key=lambda email_item: parse_email_datetime(email_item.get('date')) or datetime.min,
        reverse=True,
    )

    unique_methods = []
    for method in methods:
        if method and method not in unique_methods:
            unique_methods.append(method)

    response = {
        'success': True,
        'emails': merged,
        'method': ' / '.join(unique_methods) if unique_methods else 'aggregated',
        'has_more': has_more,
        'account_summaries': account_summaries,
    }
    if has_total_count:
        response['count'] = total_count
    if account_errors:
        response['partial'] = True
        response['account_errors'] = account_errors
    return response


def fetch_aggregated_account_emails(account: Dict[str, Any], folder: str, skip: int, top: int,
                                    source: str = 'remote', status: str = 'all',
                                    keyword: str = '', *, move_trusted_junk: bool = False) -> Dict[str, Any]:
    account_id = account.get('id')
    account_email = account.get('email')
    use_local = str(source or '').strip().lower() in {'local', 'retained', 'cache'}
    # 线程池 worker 没有请求上下文，代理解析/DB 访问需要显式推入 app context
    with app.app_context():
        try:
            if use_local:
                result = fetch_retained_normal_mail_list(
                    account, folder, skip, top, include_body=bool(keyword), status=status, keyword=keyword
                )
            elif move_trusted_junk:
                result = fetch_account_emails(account, folder, skip, top, move_trusted_junk=True)
            else:
                result = fetch_account_emails(account, folder, skip, top)
        except Exception as exc:
            return {
                'success': False,
                'account_id': account_id,
                'account_email': account_email,
                'error': build_error_payload(
                    'EMAIL_FETCH_FAILED',
                    '获取邮件失败，请检查账号配置',
                    type(exc).__name__,
                    500,
                    str(exc),
                ),
                'emails': [],
                'has_more': False,
            }

        if not result.get('success'):
            return {
                'success': False,
                'account_id': account_id,
                'account_email': account_email,
                'error': result.get('error') or '获取邮件失败',
                'details': result.get('details'),
                'emails': [],
                'has_more': False,
            }

        raw_emails = result.get('emails') or []
        new_message_ids = []
        if (
            not use_local
            and is_normal_mail_local_retention_enabled()
        ):
            storage_folder = normalize_folder_name(folder)
            if skip == 0:
                new_message_ids = find_new_retained_normal_mail_identifiers(
                    account, storage_folder, raw_emails
                )
            upsert_retained_normal_mail_list_items(account, storage_folder, raw_emails)
            if skip == 0 and new_message_ids:
                enqueue_inbox_mail_precheck(account, raw_emails, new_message_ids, folder=storage_folder)

        emails = [
            annotate_aggregated_email_item(email_item, account)
            for email_item in raw_emails
        ]
        strip_email_list_bodies(emails)
        response = {
            'success': True,
            'account_id': account_id,
            'account_email': account_email,
            'emails': emails,
            'method': result.get('method') or ('Local Retention' if use_local else ''),
            'has_more': bool(result.get('has_more')),
            'folder_summaries': result.get('folder_summaries'),
            'source': 'local' if use_local else 'remote',
        }
        if result.get('partial'):
            response['partial'] = True
            response['details'] = result.get('details') or {}
        if result.get('count') is not None:
            response['count'] = int(result.get('count') or 0)
        if result.get('trusted_junk_moved'):
            response['trusted_junk_moved'] = result['trusted_junk_moved']
        if new_message_ids:
            response['new_count'] = len(new_message_ids)
            response['new_message_ids'] = new_message_ids
        return response


@app.route('/api/emails/aggregated', methods=['GET', 'POST'])
@login_required
@manual_mail_fetch_async
def api_get_aggregated_emails():
    """聚合当前分组内普通账号的邮件列表。

    分页语义与单账号 folder=all 类似：skip/top 作用于每个账号各自的拉取；
    返回前按邮件时间倒序合并。has_more 表示任一账号仍有更多邮件。
    """
    group_id = request.args.get('group_id', type=int)
    if not group_id:
        return jsonify({
            'success': False,
            'error': build_error_payload(
                'INVALID_GROUP',
                '缺少 group_id',
                'ValidationError',
                400,
                'group_id is required',
            ),
        }), 400

    group = get_group_by_id(group_id)
    if not group:
        return jsonify({
            'success': False,
            'error': build_error_payload(
                'GROUP_NOT_FOUND',
                '分组不存在',
                'NotFoundError',
                404,
                f'group_id={group_id}',
            ),
        }), 404

    folder_name = normalize_folder_name(request.args.get('folder', 'all'))
    if folder_name not in AGGREGATED_INBOX_FOLDERS:
        return jsonify({
            'success': False,
            'error': build_error_payload(
                'INVALID_FOLDER',
                f'folder 参数无效，支持: {", ".join(sorted(AGGREGATED_INBOX_FOLDERS))}',
                'ValidationError',
                400,
                f'folder={folder_name}',
            ),
        }), 400

    skip = parse_non_negative_int(request.args.get('skip', 0), 0)
    top = parse_non_negative_int(request.args.get('top', 20), 20, max_value=50)
    status_name = normalize_mail_status_filter(request.args.get('status', 'all'))
    keyword = str(request.args.get('keyword') or '').strip().lower()
    source_raw = str(request.args.get('source') or '').strip().lower()
    local_only = str(request.args.get('local_only') or '').strip().lower() in {
        '1', 'true', 'yes', 'on'
    }
    use_local = source_raw in {'local', 'retained', 'cache'} or local_only
    move_trusted_junk = request.method == 'POST' and not use_local
    if use_local and not is_normal_mail_local_retention_enabled():
        return jsonify({
            'success': False,
            'error': build_error_payload(
                'LOCAL_RETENTION_DISABLED',
                '普通邮箱本地保留未开启，无法聚合读取本地邮件',
                'ValidationError',
                400,
                'normal_mail_local_retention_enabled=false',
            ),
            'local_retention_enabled': False,
        }), 400

    accounts = load_accounts(group_id, include_descendants=True)
    active_accounts = [
        account for account in accounts
        if str(account.get('status') or 'active').strip().lower() != 'inactive'
        and bool(account.get('aggregated_inbox_enabled'))
    ]
    accounts_total = len(active_accounts)
    accounts_truncated = accounts_total > AGGREGATED_INBOX_MAX_ACCOUNTS
    selected_accounts = active_accounts[:AGGREGATED_INBOX_MAX_ACCOUNTS]
    progress = begin_mail_fetch_progress(
        request.args.get('progress_id'), [account['email'] for account in selected_accounts]
    ) if not use_local else None

    if not selected_accounts:
        if progress:
            progress.finish({'success': True})
        return jsonify({
            'success': True,
            'emails': [],
            'method': 'aggregated',
            'has_more': False,
            'group_id': group_id,
            'folder': folder_name,
            'skip': skip,
            'top': top,
            'source': 'local' if use_local else 'remote',
            'accounts_total': accounts_total,
            'accounts_used': 0,
            'accounts_truncated': False,
            'account_summaries': [],
            'unread_by_account': {},
            'unread_total': 0,
        })

    account_results: List[Dict[str, Any]] = []
    max_workers = min(AGGREGATED_INBOX_MAX_WORKERS, len(selected_accounts))
    fetch_source = 'local' if use_local else 'remote'
    def fetch_account_with_progress(account):
        if progress:
            progress.start_unit(account['email'])
        try:
            result = fetch_aggregated_account_emails(
                account, folder_name, skip, top, fetch_source, status_name, keyword,
                **({'move_trusted_junk': True} if move_trusted_junk else {}),
            )
        except Exception:
            if progress:
                progress.finish_unit(account['email'], {'success': False})
            raise
        if progress:
            progress.finish_unit(account['email'], result)
        return result

    with ThreadPoolExecutor(max_workers=max_workers, thread_name_prefix='agg-mail-fetch') as executor:
        future_map = {
            executor.submit(
                fetch_account_with_progress,
                account,
            ): account
            for account in selected_accounts
        }
        for future in as_completed(future_map):
            account = future_map[future]
            try:
                account_results.append(future.result())
            except Exception as exc:
                account_results.append({
                    'success': False,
                    'account_id': account.get('id'),
                    'account_email': account.get('email'),
                    'error': build_error_payload(
                        'EMAIL_FETCH_FAILED',
                        '获取邮件失败，请检查账号配置',
                        type(exc).__name__,
                        500,
                        str(exc),
                    ),
                    'emails': [],
                    'has_more': False,
                })

    merged = merge_aggregated_account_results(account_results)
    if progress:
        progress.finish(merged)
        merged['fetch_progress'] = progress.snapshot()
    # 本地聚合：即使各账号本地都为空，也返回 success（空列表），便于前端提示手动刷新
    if use_local and not merged.get('success'):
        has_hard_failure = any(
            item.get('error') and not item.get('success')
            for item in account_results
        )
        if not has_hard_failure or all(
            not (item.get('emails') or []) for item in account_results
        ):
            # 全部失败但本地无数据时仍给空成功，避免把「无缓存」当成 502
            if all(not item.get('success') for item in account_results):
                # 若错误是本地保留关闭等硬错误，保留原失败；其余视为空本地
                first_error = next(
                    (item.get('error') for item in account_results if item.get('error')),
                    None,
                )
                error_code = ''
                if isinstance(first_error, dict):
                    error_code = str(first_error.get('code') or '')
                if error_code not in {'LOCAL_RETENTION_DISABLED'}:
                    merged = {
                        'success': True,
                        'emails': [],
                        'method': 'Local Retention',
                        'has_more': False,
                        'account_summaries': merged.get('account_summaries') or [],
                        'partial': bool(merged.get('account_errors')),
                        'account_errors': merged.get('account_errors') or [],
                    }
    merged['group_id'] = group_id
    merged['folder'] = folder_name
    merged['skip'] = skip
    merged['top'] = top
    merged['source'] = 'local' if use_local else 'remote'
    merged['accounts_total'] = accounts_total
    merged['accounts_used'] = len(selected_accounts)
    merged['accounts_truncated'] = accounts_truncated
    if use_local and merged.get('success') and not merged.get('method'):
        merged['method'] = 'Local Retention'
    if merged.get('success'):
        unread_account_ids = [
            int(account['id'])
            for account in selected_accounts
            if account.get('id') is not None
        ]
        unread_by_account = get_account_unread_counts_map(unread_account_ids)
        # JSON 键统一为字符串，便于前端 Object.entries 使用
        merged['unread_by_account'] = {
            str(account_id): int(count)
            for account_id, count in unread_by_account.items()
        }
        merged['unread_total'] = int(sum(unread_by_account.values()))
    status_code = 200 if merged.get('success') else 502
    return jsonify(merged), status_code


@app.route('/api/emails/note', methods=['PUT'])
@login_required
def api_put_email_note():
    """Save or clear a local per-email note. Empty note deletes the row."""
    data = request.get_json(silent=True) or {}
    email_addr = str(data.get('email') or '').strip()
    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'}), 404

    message_id = normalize_email_note_message_id(data.get('message_id') or data.get('id'))
    if not message_id:
        return jsonify({'success': False, 'error': '缺少邮件 ID'}), 400

    folder = normalize_folder_name(data.get('folder') or 'inbox')
    folder = normalize_email_note_folder(folder)
    if not folder or folder in {'all', 'both', 'combined'}:
        return jsonify({'success': False, 'error': 'folder 参数无效'}), 400

    id_mode = normalize_email_note_id_mode(data.get('id_mode'))
    account_id = int(account.get('id') or 0)
    account_email = account.get('email') or email_addr
    contact = extract_first_email_address(data.get('contact') or data.get('contact_email'))
    if not contact:
        contact = resolve_contact_email_for_item(
            {
                'from': data.get('from') or data.get('sender'),
                'reply_to': data.get('reply_to'),
                'to': data.get('to'),
                'subject': data.get('subject'),
                'body': data.get('body') or data.get('body_preview'),
                'account_email': account_email,
            },
            account_email,
        )
    if not contact:
        retained = fetch_retained_normal_mail_detail(account, folder, message_id, id_mode)
        detail = (retained or {}).get('email') or {}
        contact = resolve_contact_email_for_item(detail, account_email)

    db = get_db()
    try:
        note = save_email_note(
            db,
            account_id=account_id,
            folder=folder,
            message_id=message_id,
            id_mode=id_mode,
            note=data.get('note'),
            commit=False,
        )
        if contact:
            save_contact_note(
                db,
                account_id=account_id,
                contact_email=contact,
                note=note,
                commit=False,
            )
        db.commit()
    except ValueError:
        db.rollback()
        return jsonify({'success': False, 'error': '参数不完整'}), 400
    except Exception:
        db.rollback()
        return jsonify({'success': False, 'error': '备注保存失败'}), 500

    return jsonify({
        'success': True,
        'note': note,
        'contact_email': contact,
        'contact_note': note if contact else '',
        'message_id': message_id,
        'folder': folder,
        'id_mode': id_mode,
        'max_length': EMAIL_NOTE_MAX_LENGTH,
    })


@app.route('/api/emails/contact-history', methods=['GET'])
@login_required
def api_contact_history():
    """List locally retained messages for a contact. Grouped by customer email only."""
    email_addr = str(request.args.get('email') or '').strip()
    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'}), 404

    contact = extract_first_email_address(request.args.get('contact'))
    message_id = str(request.args.get('message_id') or '').strip()
    folder = normalize_folder_name(request.args.get('folder') or 'inbox')
    id_mode = str(request.args.get('id_mode') or '').strip().lower()
    limit = parse_non_negative_int(
        request.args.get('limit', CONTACT_HISTORY_DEFAULT_LIMIT),
        CONTACT_HISTORY_DEFAULT_LIMIT,
        CONTACT_HISTORY_MAX_LIMIT,
    )
    if limit < 1:
        limit = CONTACT_HISTORY_DEFAULT_LIMIT
    offset = parse_non_negative_int(request.args.get('offset', 0), 0)

    retention_enabled = bool(is_normal_mail_local_retention_enabled())
    if not contact and message_id and retention_enabled:
        retained = fetch_retained_normal_mail_detail(account, folder, message_id, id_mode)
        detail = (retained or {}).get('email') or {}
        contact = extract_first_email_address(detail.get('reply_to') or detail.get('from'))

    payload = {
        'success': True,
        'retention_enabled': retention_enabled,
        'contact_email': contact,
        'thread_key': '',
        'thread_strategy': 'contact_email',
        'emails': [],
        'total': 0,
        'has_more': False,
        'reason': '',
    }
    if not retention_enabled:
        payload['reason'] = 'local_retention_disabled'
        return jsonify(payload)
    if not contact:
        payload['reason'] = 'contact_missing'
        return jsonify(payload)

    result = fetch_local_contact_history(
        get_db(),
        account_id=int(account.get('id') or 0),
        account_email=account.get('email') or email_addr,
        contact_email=contact,
        current_message_id=message_id,
        limit=limit,
        offset=offset,
        include_current=True,
        include_body=False,
    )
    payload.update(result)
    payload['success'] = True
    payload['retention_enabled'] = True
    attach_notes_to_email_items(
        get_db(),
        payload.get('emails') or [],
        default_account_id=int(account.get('id') or 0),
        default_folder=folder,
        default_account_email=account.get('email') or email_addr,
    )
    return jsonify(payload)


def fetch_manual_account_emails(account, folder, skip, top, **kwargs):
    if request.method == 'POST':
        kwargs['move_trusted_junk'] = True
    progress = begin_mail_fetch_progress(
        request.args.get('progress_id'), ('inbox', 'junkemail') if folder == 'all' else (folder,)
    )
    try:
        if progress:
            result = fetch_account_emails(account, folder, skip, top, progress=progress, **kwargs)
        else:
            result = fetch_account_emails(account, folder, skip, top, **kwargs)
    except Exception:
        if progress:
            progress.finish({'success': False})
        raise
    if progress:
        progress.finish(result)
        result['fetch_progress'] = progress.snapshot()
    return result


@app.route('/api/emails/<email_addr>', methods=['GET', 'POST'])
@login_required
@manual_mail_fetch_async
def api_get_emails(email_addr):
    """获取邮件列表（支持分页，不使用缓存）"""
    account = get_account_by_email(email_addr)

    if not account:
        error_payload = build_error_payload(
            "ACCOUNT_NOT_FOUND",
            "账号不存在",
            "NotFoundError",
            404,
            f"email={email_addr}"
        )
        return jsonify({'success': False, 'error': error_payload})

    folder = normalize_folder_name(request.args.get('folder', 'inbox'))
    local_retention_request = is_local_retention_request()
    if local_retention_request:
        skip = parse_non_negative_int(request.args.get('skip', 0), 0)
        top = parse_non_negative_int(request.args.get('top', 20), 20)
        status_name = normalize_mail_status_filter(request.args.get('status', 'all'))
        return jsonify(fetch_retained_normal_mail_list(
            account, folder, skip, top, status=status_name
        ))
    skip = parse_non_negative_int(request.args.get('skip', 0), 0)
    top = parse_non_negative_int(request.args.get('top', 20), 20, 50)
    result = fetch_manual_account_emails(account, folder, skip, top)
    return jsonify(result)


@app.route('/api/emails/fetch-progress/<request_id>')
@login_required
def api_mail_fetch_progress(request_id):
    progress = get_mail_fetch_progress(request_id)
    payload = {'success': True, 'progress': progress}
    if request.args.get('result') == '1':
        payload.update(get_async_mail_fetch_result(request_id))
    response = jsonify(payload)
    response.headers['Cache-Control'] = 'no-store'
    return response


@app.route('/api/emails/mark-read', methods=['POST'])
@login_required
def api_mark_emails_read():
    """批量标记邮件为已读/未读。"""
    data = request.json or {}
    email_addr = str(data.get('email') or '').strip()
    method = str(data.get('method') or 'graph').strip().lower()
    is_read_raw = data.get('is_read', True)
    if isinstance(is_read_raw, str):
        is_read = is_read_raw.strip().lower() in {'1', 'true', 'yes', 'on'}
    else:
        is_read = bool(is_read_raw)
    fallback_folder = normalize_folder_name(data.get('folder', 'inbox'))
    raw_items = data.get('items') if data.get('items') is not None else data.get('ids', [])
    items = normalize_email_action_items(raw_items, fallback_folder)
    if not email_addr or not items:
        return jsonify({'success': False, 'error': '参数不完整'})

    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    fallback_id_mode = 'graph' if method == 'graph' else 'uid'
    mark_retained_normal_mail_rows_read_requested(
        account, items, is_read=is_read, fallback_id_mode=fallback_id_mode
    )

    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)
    if account.get('account_type') == 'imap':
        result = mark_imap_account_emails_read(account, items, proxy_url, is_read=is_read)
        result['is_read'] = is_read
        return jsonify(result)

    graph_items, imap_items = split_email_action_items_by_method(items, method)
    results = []
    if graph_items:
        results.append(mark_graph_items_read(
            account, graph_items, proxy_url, fallback_proxy_urls, is_read=is_read
        ))
    if imap_items:
        results.append(mark_oauth_imap_items_read(
            account, imap_items, proxy_url, fallback_proxy_urls, is_read=is_read
        ))
    merged = merge_email_action_results(results)
    merged['is_read'] = is_read
    return jsonify(merged)


@app.route('/api/emails/mark-flag', methods=['POST'])
@login_required
def api_mark_emails_flag():
    """批量标记/取消邮件 Flag（星标）。"""
    data = request.json or {}
    email_addr = str(data.get('email') or '').strip()
    method = str(data.get('method') or 'graph').strip().lower()
    flagged_raw = data.get('flagged', True)
    if isinstance(flagged_raw, str):
        flagged = flagged_raw.strip().lower() in {'1', 'true', 'yes', 'on'}
    else:
        flagged = bool(flagged_raw)
    fallback_folder = normalize_folder_name(data.get('folder', 'inbox'))
    raw_items = data.get('items') if data.get('items') is not None else data.get('ids', [])
    items = normalize_email_action_items(raw_items, fallback_folder)
    if not email_addr or not items:
        return jsonify({'success': False, 'error': '参数不完整'})

    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)
    if account.get('account_type') == 'imap':
        result = mark_imap_account_emails_flagged(account, items, flagged, proxy_url)
        result['flagged'] = flagged
        return jsonify(result)

    graph_items, imap_items = split_email_action_items_by_method(items, method)
    results = []
    if graph_items:
        results.append(mark_graph_items_flagged(account, graph_items, flagged, proxy_url, fallback_proxy_urls))
    if imap_items:
        results.append(mark_oauth_imap_items_flagged(account, imap_items, flagged, proxy_url, fallback_proxy_urls))
    merged = merge_email_action_results(results)
    merged['flagged'] = flagged
    return jsonify(merged)


@app.route('/api/emails/retain-bodies', methods=['POST'])
@login_required
def api_retain_email_bodies():
    """按服务器端上限为已保留的普通邮箱列表行补齐正文。"""
    data = request.json or {}
    email_addr = str(data.get('email') or '').strip()
    fallback_folder = normalize_folder_name(data.get('folder', 'inbox'))
    fallback_method = str(data.get('method') or 'graph').strip().lower()
    raw_items = data.get('items')
    if raw_items is None:
        raw_items = data.get('ids', [])
    items = normalize_body_retention_items(raw_items, fallback_folder, fallback_method)
    if not email_addr or not items:
        return jsonify({'success': False, 'error': '参数不完整'})

    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})
    if not is_normal_mail_local_retention_enabled():
        return jsonify({
            'success': False,
            'error': '普通邮箱本地保留未启用',
            'local_retention_enabled': False,
            'cached_count': 0,
            'skipped_count': len(items),
            'failed_count': 0,
            'limit': RETAINED_MAIL_BODY_FETCH_LIMIT,
            'results': [],
            'errors': [],
        })

    return jsonify(retain_normal_mail_bodies(account, items))


@app.route('/api/emails/delete', methods=['POST'])
@login_required
def api_delete_emails():
    """批量删除邮件（永久删除）"""
    data = request.get_json(silent=True) or {}
    if not isinstance(data, dict):
        data = {}
    email_addr = str(data.get('email') or '').strip()
    method = str(data.get('method') or 'graph').strip().lower()
    fallback_folder = normalize_folder_name(data.get('folder', 'inbox'))
    raw_items = data.get('items') if data.get('items') is not None else data.get('ids', [])
    items = normalize_email_action_items(raw_items, fallback_folder)
    if not email_addr or not items:
        return jsonify({'success': False, 'error': '参数不完整'})

    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)
    if account.get('account_type') == 'imap':
        return jsonify(delete_imap_account_emails(account, items, proxy_url))

    graph_items, imap_items = split_email_action_items_by_method(items, method)
    results = []
    if graph_items:
        graph_res = delete_graph_items(account, graph_items, proxy_url, fallback_proxy_urls)
        results.append(graph_res)
        graph_error = graph_res.get('error', '')
        # 代理错误时不回退 IMAP，避免无意义的二次失败
        if (
            not graph_res.get('success')
            and graph_res.get('success_count', 0) == 0
            and isinstance(graph_error, str)
            and 'ProxyError' in graph_error
            and not imap_items
        ):
            return jsonify(graph_res)
    if imap_items:
        results.append(delete_oauth_imap_items(account, imap_items, proxy_url, fallback_proxy_urls))
    return jsonify(merge_email_action_results(results))


@app.route('/api/emails/move-to-inbox-and-trust', methods=['POST'])
@login_required
def api_move_emails_to_inbox_and_trust():
    """将垃圾邮件移到收件箱，并把发件人写入该账号的信任列表。"""
    data = request.get_json(silent=True) or {}
    if not isinstance(data, dict):
        data = {}
    email_addr = str(data.get('email') or '').strip()
    method = str(data.get('method') or 'graph').strip().lower()
    fallback_folder = normalize_folder_name(data.get('folder', 'junkemail'))
    raw_items = data.get('items') if data.get('items') is not None else data.get('ids', [])
    items = normalize_email_move_trust_items(raw_items, fallback_folder)
    if not email_addr or not items:
        return jsonify({'success': False, 'error': '参数不完整'})

    junk_items = [
        item for item in items
        if str(item.get('folder') or '').strip().lower() == 'junkemail'
    ]
    if not junk_items:
        return jsonify({'success': False, 'error': '请选择垃圾邮件'})

    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)
    if account.get('account_type') == 'imap':
        move_result = move_imap_account_emails_to_inbox(account, junk_items, proxy_url)
    else:
        graph_items, imap_items = split_email_action_items_by_method(junk_items, method)
        results = []
        if graph_items:
            graph_res = move_graph_items_to_inbox(account, graph_items, proxy_url, fallback_proxy_urls)
            results.append(graph_res)
            graph_error = graph_res.get('error', '')
            if (
                not graph_res.get('success')
                and graph_res.get('success_count', 0) == 0
                and isinstance(graph_error, str)
                and 'ProxyError' in graph_error
                and not imap_items
            ):
                move_result = graph_res
                move_result['trusted_senders'] = []
                move_result['trusted_count'] = 0
                return jsonify(move_result)
        if imap_items:
            results.append(move_oauth_imap_items_to_inbox(
                account, imap_items, proxy_url, fallback_proxy_urls
            ))
        move_result = merge_email_action_results(results)
        moved_id_map = {}
        for result in results:
            if isinstance(result.get('moved_id_map'), dict):
                moved_id_map.update(result['moved_id_map'])
        if moved_id_map:
            move_result['moved_id_map'] = moved_id_map

    moved_ids = {
        str(message_id or '').strip()
        for message_id in (
            move_result.get('moved_ids')
            or move_result.get('updated_ids')
            or move_result.get('deleted_ids')
            or []
        )
        if str(message_id or '').strip()
    }
    if not moved_ids and move_result.get('success'):
        moved_ids = {item['id'] for item in junk_items}

    trusted_candidates = [
        item.get('from')
        for item in junk_items
        if item.get('id') in moved_ids and item.get('from')
    ]
    trusted_senders = upsert_account_trusted_senders(account.get('id'), trusted_candidates)
    move_result['moved_ids'] = list(moved_ids)
    move_result['trusted_senders'] = trusted_senders
    move_result['trusted_count'] = len(trusted_senders)
    return jsonify(move_result)


@app.route('/api/accounts/<email_addr>/trusted-senders', methods=['GET'])
@login_required
def api_list_account_trusted_senders(email_addr):
    """列出账号的信任发件人。"""
    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})
    senders = list_account_trusted_senders(account.get('id'))
    return jsonify({
        'success': True,
        'email': account.get('email'),
        'trusted_senders': senders,
        'count': len(senders),
    })


@app.route('/api/email/<email_addr>/<path:message_id>/raw')
@login_required
def api_get_raw_email(email_addr, message_id):
    """获取原始 MIME 邮件源码。"""
    account = get_account_by_email(email_addr)

    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    method = request.args.get('method', 'graph')
    folder = normalize_folder_name(request.args.get('folder', 'inbox'))
    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)

    id_mode = str(request.args.get('id_mode') or 'uid').strip().lower() or 'uid'
    raw_content = None
    try:
        if account.get('account_type') == 'imap':
            raw_content = get_raw_email_imap_generic(
                account['email'],
                account.get('imap_password', ''),
                account.get('imap_host', ''),
                account.get('imap_port', 993),
                message_id,
                folder,
                account.get('provider', 'custom'),
                proxy_url,
                id_mode,
            )
        elif method == 'graph':
            raw_content = get_raw_email_graph(
                account['client_id'],
                account['refresh_token'],
                message_id,
                proxy_url,
                fallback_proxy_urls,
            )
            if raw_content is None:
                raw_content = get_raw_email_imap(
                    account['email'],
                    account['client_id'],
                    account['refresh_token'],
                    message_id,
                    folder,
                    proxy_url,
                    fallback_proxy_urls,
                    id_mode,
                )
        else:
            raw_content = get_raw_email_imap(
                account['email'],
                account['client_id'],
                account['refresh_token'],
                message_id,
                folder,
                proxy_url,
                fallback_proxy_urls,
                id_mode,
            )
    except ImapMessageIdentityError as exc:
        return jsonify(imap_identity_error_result(exc))

    if raw_content is None:
        return jsonify({'success': False, 'error': '获取原始邮件失败'})

    if isinstance(raw_content, str):
        raw_text = raw_content
    else:
        raw_text = bytes(raw_content).decode('utf-8', errors='replace')

    safe_message_id = re.sub(r'[^A-Za-z0-9_.-]+', '_', str(message_id)).strip('_') or 'message'
    return jsonify({
        'success': True,
        'raw': raw_text,
        'filename': f'{safe_message_id}.eml',
        'warning': '原始邮件包含完整邮件头和路由信息，请谨慎分享。'
    })


def normalize_email_detail_error(error: Any, fallback_message: str = '获取邮件详情失败') -> Dict[str, Any]:
    if isinstance(error, dict) and error.get('message'):
        return error
    if isinstance(error, str) and error.strip():
        message = error.strip()
    else:
        message = fallback_message
    return build_error_payload(
        'EMAIL_DETAIL_FETCH_FAILED',
        message,
        'EmailDetailError',
        502,
        '',
    )


def is_microsoft_mailbox_account(account: Any) -> bool:
    if not account:
        return False
    account_type = str(account.get('account_type') or 'outlook').strip().lower()
    provider = str(account.get('provider') or '').strip().lower()
    if account_type == 'imap':
        return False
    return account_type == 'outlook' or provider in {'outlook', 'microsoft', 'hotmail', 'live'}


def should_try_oauth_imap_detail(folder: str, id_mode: str) -> bool:
    folder_name = normalize_folder_name(folder)
    if folder_name.startswith('graph:'):
        return False
    return str(id_mode or '').strip().lower() != 'graph'


def fetch_local_retained_email_detail(account, folder, message_id, id_mode='', restrict_to_folder=False):
    if not is_normal_mail_local_retention_enabled():
        return None

    folder_name = normalize_folder_name(folder)
    folder_candidates = []
    if folder_name and folder_name != 'all':
        folder_candidates.append(folder_name)
    if not restrict_to_folder:
        folder_candidates.append('all')

    id_mode_candidates = []
    requested_id_mode = str(id_mode or '').strip().lower()
    if requested_id_mode:
        id_mode_candidates.append(requested_id_mode)
    id_mode_candidates.append('')

    seen = set()
    for folder_candidate in folder_candidates:
        for id_mode_candidate in id_mode_candidates:
            lookup_key = (folder_candidate, id_mode_candidate)
            if lookup_key in seen:
                continue
            seen.add(lookup_key)
            retained_detail = fetch_retained_normal_mail_detail(
                account, folder_candidate, message_id, id_mode_candidate
            )
            if retained_detail and not retained_detail_has_incomplete_attachment_metadata(retained_detail):
                return retained_detail
    return None


def fetch_email_detail_for_account(account, message_id, method='graph', folder='inbox',
                                   id_mode='', prefer_local=False, share_folder_scope=False):
    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)

    if prefer_local:
        retained_detail = fetch_local_retained_email_detail(
            account, folder, message_id, id_mode, restrict_to_folder=share_folder_scope
        )
        if retained_detail:
            return retained_detail

    if account.get('account_type') == 'imap':
        result = fetch_imap_account_detail_response(
            account, folder, message_id, method, id_mode, proxy_url
        )
        if result.get('success'):
            return result
        retained_detail = fetch_local_retained_email_detail(
            account, folder, message_id, id_mode, restrict_to_folder=share_folder_scope
        )
        if retained_detail:
            return retained_detail
        return {
            'success': False,
            'error': normalize_email_detail_error(result.get('error')),
            'method': result.get('method') or 'IMAP (Generic)',
            'details': {'imap_generic': result.get('error')} if result.get('error') else {},
        }

    attempts: Dict[str, Any] = {}
    stored_channel = get_account_authorization_type(account)
    method_name = str(method or 'graph').strip().lower()
    if stored_channel:
        channel_order = get_outlook_mail_channel_order(account)
    elif method_name == 'imap':
        # 显式的 IMAP ID 可能是 UID/sequence，不能误传给 Graph。
        channel_order = ('imap',)
    elif is_microsoft_mailbox_account(account):
        channel_order = ('graph', 'imap')
    else:
        channel_order = ('imap', 'graph')
    last_method_label = ''

    for channel in channel_order:
        if channel == 'graph':
            if share_folder_scope:
                graph_result = fetch_graph_detail_response(
                    account, folder, message_id, 'graph', id_mode, proxy_url,
                    fallback_proxy_urls, folder_scope=folder,
                )
            else:
                graph_result = fetch_graph_detail_response(
                    account, folder, message_id, 'graph', id_mode, proxy_url, fallback_proxy_urls
                )
            if graph_result.get('success'):
                record_outlook_mail_channel(account, 'graph')
                return graph_result
            if graph_result.get('error') is not None:
                attempts['graph'] = graph_result.get('error')
                last_method_label = graph_result.get('method') or 'Graph API'
            continue

        if not should_try_oauth_imap_detail(folder, id_mode):
            continue

        imap_result = fetch_oauth_imap_detail_response(
            account, folder, message_id, 'imap', id_mode, proxy_url, fallback_proxy_urls
        )
        if imap_result.get('success'):
            record_outlook_mail_channel(account, 'imap')
            return imap_result
        if imap_result.get('error') is not None:
            attempts['imap_new'] = imap_result.get('error')
            last_method_label = imap_result.get('method') or 'IMAP (New)'

    retained_detail = fetch_local_retained_email_detail(
        account, folder, message_id, id_mode, restrict_to_folder=share_folder_scope
    )
    if retained_detail:
        return retained_detail

    if is_microsoft_mailbox_account(account):
        primary_error = attempts.get('graph') or attempts.get('imap_new')
    else:
        primary_error = attempts.get('imap_new') or attempts.get('graph')
    return {
        'success': False,
        'error': normalize_email_detail_error(primary_error),
        'method': last_method_label,
        'details': attempts,
        'attempted': list(attempts.keys()),
    }


@app.route('/api/email/<email_addr>/<path:message_id>')
@login_required
def api_get_email_detail(email_addr, message_id):
    """获取邮件详情"""
    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    method = request.args.get('method', 'graph')
    folder = normalize_folder_name(request.args.get('folder', 'inbox'))
    id_mode = str(request.args.get('id_mode') or '').strip().lower()
    result = fetch_email_detail_for_account(
        account,
        message_id,
        method,
        folder,
        id_mode,
        prefer_local=is_prefer_local_detail_request(),
    )
    if result.get('success') and isinstance(result.get('email'), dict):
        prepared = dict(result)
        prepared['email'] = prepare_email_detail_inline_images(
            result.get('email'),
            email_addr,
            method=method,
            folder=folder,
            id_mode=id_mode,
        )
        attach_email_notes_to_result(prepared, account)
        if isinstance(prepared.get('email'), dict):
            prepared['email']['is_shopify_order'] = is_shopify_order(prepared['email'])
            if prepared['email']['is_shopify_order']:
                prepared['email']['shopify_order'] = extract_shopify_order_details(prepared['email'])
            annotate_self_copy_items(
                account.get('email'),
                [prepared['email']],
                default_folder=folder,
                prefer_default_folder=True,
            )
        return jsonify(prepared)
    return jsonify(result)


def download_email_attachment_for_account(account, method, message_id, attachment_id, folder, proxy_url, fallback_proxy_urls, id_mode=''):
    if account.get('account_type') == 'imap':
        return download_email_attachment_imap_generic_result(
            account['email'],
            account.get('imap_password', ''),
            account.get('imap_host', ''),
            account.get('imap_port', 993),
            message_id,
            attachment_id,
            folder,
            account.get('provider', 'custom'),
            proxy_url,
            id_mode or 'uid',
        )

    if method == 'graph':
        return download_email_attachment_graph_result(
            account['client_id'],
            account['refresh_token'],
            message_id,
            attachment_id,
            proxy_url,
            fallback_proxy_urls,
        )

    return download_email_attachment_imap_result(
        account['email'],
        account['client_id'],
        account['refresh_token'],
        message_id,
        attachment_id,
        folder,
        proxy_url,
        fallback_proxy_urls,
        id_mode,
    )


def get_email_attachment_metadata_for_download(account, method, message_id, folder, proxy_url, fallback_proxy_urls, id_mode=''):
    if account.get('account_type') == 'imap':
        detail_result = get_email_detail_imap_generic_result(
            account['email'],
            account.get('imap_password', ''),
            account.get('imap_host', ''),
            account.get('imap_port', 993),
            message_id,
            folder,
            account.get('provider', 'custom'),
            proxy_url,
            id_mode or 'uid',
        )
        if detail_result.get('success'):
            return {'success': True, 'attachments': detail_result.get('email', {}).get('attachments', [])}
        return {'success': False, 'error': detail_result.get('error', '获取附件列表失败')}

    if method == 'graph':
        attachments = get_email_attachments_graph(
            account['client_id'],
            account['refresh_token'],
            message_id,
            proxy_url,
            fallback_proxy_urls,
        )
        if attachments is None:
            return {'success': False, 'error': '获取附件列表失败'}
        return {'success': True, 'attachments': attachments}

    detail = get_email_detail_imap(
        account['email'],
        account['client_id'],
        account['refresh_token'],
        message_id,
        folder,
        proxy_url,
        fallback_proxy_urls,
        id_mode or 'uid',
    )
    if detail:
        return {'success': True, 'attachments': detail.get('attachments', [])}
    return {'success': False, 'error': '获取附件列表失败'}


def build_zip_attachment_name(filename, used_names):
    filename = sanitize_attachment_filename(filename, 'attachment')
    name_root, dot, extension = filename.rpartition('.')
    if not dot or not name_root:
        name_root = filename
        extension = ''

    candidate = filename
    counter = 2
    while candidate in used_names:
        suffix = f" ({counter})"
        candidate = f"{name_root}{suffix}.{extension}" if extension else f"{name_root}{suffix}"
        counter += 1
    used_names.add(candidate)
    return candidate


ZIP_STREAM_CHUNK_SIZE = 64 * 1024


class StreamingZipBuffer:
    def __init__(self):
        self._position = 0
        self._chunks = []

    def write(self, data):
        if not data:
            return 0
        chunk = bytes(data)
        self._chunks.append(chunk)
        self._position += len(chunk)
        return len(chunk)

    def tell(self):
        return self._position

    def seek(self, *_args, **_kwargs):
        raise OSError('streaming zip buffer does not support seek')

    def flush(self):
        pass

    def drain(self):
        chunks = self._chunks
        self._chunks = []
        return chunks


def iter_zip_content_chunks(content, chunk_size=ZIP_STREAM_CHUNK_SIZE):
    if isinstance(content, str):
        content = content.encode('utf-8')
    content = content or b''
    for offset in range(0, len(content), chunk_size):
        yield content[offset:offset + chunk_size]


def drain_streaming_zip_buffer(zip_buffer):
    for chunk in zip_buffer.drain():
        if chunk:
            yield chunk


def stringify_attachment_download_error(error):
    if isinstance(error, dict):
        return str(error.get('message') or error.get('code') or error)
    return str(error or '获取附件失败')


def stream_email_attachments_zip(account, method, message_id, attachments, folder, proxy_url, fallback_proxy_urls, id_mode=''):
    import zipfile

    zip_buffer = StreamingZipBuffer()
    used_names = set()
    error_lines = []

    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED, allowZip64=True) as archive:
        for attachment in attachments:
            result = download_email_attachment_for_account(
                account,
                method,
                message_id,
                attachment.get('id'),
                folder,
                proxy_url,
                fallback_proxy_urls,
                attachment.get('id_mode') or id_mode,
            )
            if not result.get('success'):
                attachment_name = sanitize_attachment_filename(
                    attachment.get('name', ''),
                    str(attachment.get('id') or 'attachment')
                )
                error_lines.append(f"{attachment_name}: {stringify_attachment_download_error(result.get('error'))}")
                continue

            zip_name = build_zip_attachment_name(
                result.get('filename') or attachment.get('name') or 'attachment',
                used_names
            )
            content = result.get('content', b'') or b''
            with archive.open(zip_name, 'w') as entry:
                yield from drain_streaming_zip_buffer(zip_buffer)
                for chunk in iter_zip_content_chunks(content):
                    entry.write(chunk)
                    yield from drain_streaming_zip_buffer(zip_buffer)
            yield from drain_streaming_zip_buffer(zip_buffer)

        if error_lines:
            error_name = build_zip_attachment_name('download-errors.txt', used_names)
            error_content = '\n'.join(error_lines)
            with archive.open(error_name, 'w') as entry:
                yield from drain_streaming_zip_buffer(zip_buffer)
                for chunk in iter_zip_content_chunks(error_content):
                    entry.write(chunk)
                    yield from drain_streaming_zip_buffer(zip_buffer)
            yield from drain_streaming_zip_buffer(zip_buffer)

    yield from drain_streaming_zip_buffer(zip_buffer)


@app.route('/api/email/<email_addr>/<path:message_id>/attachments/download-all')
@login_required
def api_download_all_email_attachments(email_addr, message_id):
    """打包下载邮件所有附件"""
    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    method = request.args.get('method', 'graph')
    folder = normalize_folder_name(request.args.get('folder', 'inbox'))
    id_mode = str(request.args.get('id_mode') or '').strip().lower()
    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)
    metadata_result = get_email_attachment_metadata_for_download(
        account,
        method,
        message_id,
        folder,
        proxy_url,
        fallback_proxy_urls,
        id_mode,
    )
    if not metadata_result.get('success'):
        return jsonify({'success': False, 'error': metadata_result.get('error', '获取附件列表失败')})

    attachments = [attachment for attachment in metadata_result.get('attachments', []) if attachment.get('id')]
    if not attachments:
        return jsonify({'success': False, 'error': '没有可下载附件'})

    response = Response(
        stream_email_attachments_zip(
            account,
            method,
            message_id,
            attachments,
            folder,
            proxy_url,
            fallback_proxy_urls,
            id_mode,
        ),
        mimetype='application/zip'
    )
    response.headers['Content-Disposition'] = "attachment; filename*=UTF-8''attachments.zip"
    response.headers['Cache-Control'] = 'no-store'
    return response


@app.route('/api/email/<email_addr>/<path:message_id>/attachments/<path:attachment_id>')
@login_required
def api_download_email_attachment(email_addr, message_id, attachment_id):
    """下载邮件附件"""
    account = get_account_by_email(email_addr)
    if not account:
        return jsonify({'success': False, 'error': '账号不存在'})

    method = request.args.get('method', 'graph')
    folder = normalize_folder_name(request.args.get('folder', 'inbox'))
    id_mode = str(request.args.get('id_mode') or '').strip().lower()
    proxy_url = get_account_proxy_url(account)
    fallback_proxy_urls = get_account_proxy_failover_urls(account)
    result = download_email_attachment_for_account(
        account,
        method,
        message_id,
        attachment_id,
        folder,
        proxy_url,
        fallback_proxy_urls,
        id_mode,
    )

    if not result.get('success'):
        return jsonify({'success': False, 'error': result.get('error', '获取附件失败')})

    filename = sanitize_attachment_filename(result.get('filename', ''), 'attachment')
    encoded_filename = quote(filename)
    content_type = result.get('content_type', 'application/octet-stream') or 'application/octet-stream'
    response = Response(result.get('content', b''), mimetype=content_type)
    inline = str(request.args.get('inline') or '').strip().lower() in {'1', 'true', 'yes'}
    disposition = 'inline' if inline else 'attachment'
    response.headers['Content-Disposition'] = f"{disposition}; filename*=UTF-8''{encoded_filename}"
    if inline:
        response.headers['Cache-Control'] = 'private, max-age=300'
    return response
