from __future__ import annotations

import secrets
from urllib.parse import quote as url_quote

from typing import TYPE_CHECKING, Any, Dict, List, Optional

from outlook_web.mail_datetime import parse_mail_datetime
from outlook_web.mail_identity import normalize_internet_message_id
from outlook_web.mail_reply_address import attach_preferred_reply_address
from outlook_web.mail_self_copy import SELF_COPY_HEADER

if TYPE_CHECKING:
    # These segmented files are executed into the shared `web_outlook_app`
    # globals at runtime. Importing from the assembled module keeps IDE
    # inspections from flagging the shared names as unresolved.
    from web_outlook_app import *  # noqa: F403


DIRECT_PROXY_SENTINEL = "__DIRECT__"
# PySocks 仅在 username 与 password 均为真值时启用 SOCKS5 UserPass。
# 密码为空时会退化为 NO AUTH，Resin 收不到 Platform.Account，粘性租约不会创建。
# 用非空占位密码强制走 UserPass；Resin 在 RESIN_PROXY_TOKEN="" 时接受任意密码。
SOCKS_EMPTY_PASSWORD_PLACEHOLDER = "\x00"


def resolve_socks_proxy_auth(
    username: Optional[str],
    password: Optional[str],
) -> tuple[Optional[str], Optional[str]]:
    """为 PySocks 规范化认证：有用户名但密码为空时补占位密码，确保发送 UserPass。"""
    if not username:
        return None, None
    if password:
        return username, password
    return username, SOCKS_EMPTY_PASSWORD_PLACEHOLDER


def prepare_proxy_url_for_transport(proxy_url: str) -> str:
    """把代理 URL 转成底层客户端可用的形式（修复 SOCKS 空密码不发认证）。"""
    value = str(proxy_url or "").strip()
    if not value or value == DIRECT_PROXY_SENTINEL:
        return value

    parsed = urlparse(value)
    scheme = (parsed.scheme or "").lower()
    if not scheme.startswith("socks"):
        return value

    username = unquote(parsed.username) if parsed.username else None
    if not username:
        return value

    raw_password = unquote(parsed.password) if parsed.password is not None else None
    auth_user, auth_pass = resolve_socks_proxy_auth(username, raw_password)
    if not auth_user or auth_pass is None:
        return value
    # 已有非空密码且无需改写
    if raw_password:
        return value

    host = parsed.hostname or ""
    if not host:
        return value
    if ":" in host and not host.startswith("["):
        host = f"[{host}]"
    userinfo = f"{quote(auth_user, safe='')}:{quote(auth_pass, safe='')}"
    if parsed.port is not None:
        netloc = f"{userinfo}@{host}:{parsed.port}"
    else:
        netloc = f"{userinfo}@{host}"
    rebuilt = f"{parsed.scheme}://{netloc}"
    if parsed.path:
        rebuilt += parsed.path
    if parsed.query:
        rebuilt += f"?{parsed.query}"
    if parsed.fragment:
        rebuilt += f"#{parsed.fragment}"
    return rebuilt


def build_proxies(proxy_url: str) -> Optional[Dict[str, str]]:
    """构建 requests 的 proxies 参数"""
    if not proxy_url:
        return None
    transport_url = prepare_proxy_url_for_transport(proxy_url)
    return {"http": transport_url, "https": transport_url}


def build_direct_proxies() -> Dict[str, None]:
    """显式禁用 requests 的环境代理，确保走直连"""
    return {"http": None, "https": None, "all": None}


def normalize_proxy_candidate(proxy_value: Any) -> str:
    value = str(proxy_value or '').strip()
    if not value:
        return ''
    if value.lower() == 'direct' or value == '直连':
        return DIRECT_PROXY_SENTINEL
    return value


def get_proxy_failover_candidates(primary_proxy_url: str = '',
                                  fallback_proxy_urls: Optional[List[str]] = None) -> List[tuple[str, str]]:
    primary = normalize_proxy_candidate(primary_proxy_url)
    if not primary:
        return []

    candidates: List[tuple[str, str]] = [('primary', primary)]
    seen = {primary}

    for index, raw_candidate in enumerate(fallback_proxy_urls or [], start=1):
        candidate = normalize_proxy_candidate(raw_candidate)
        if not candidate or candidate in seen:
            continue
        seen.add(candidate)
        candidates.append((f'fallback{index}', candidate))

    return candidates


def is_proxy_connection_error(exc: Exception) -> bool:
    if isinstance(exc, requests.exceptions.ProxyError):
        return True
    if isinstance(exc, requests.exceptions.ConnectTimeout):
        return True
    if not isinstance(exc, requests.exceptions.ConnectionError):
        return False
    message = str(exc).lower()
    return any(marker in message for marker in (
        'socks',
        'proxy',
        'tunnel connection failed',
        'connection refused',
        'host unreachable',
    ))


def should_retry_next_proxy(exc: Exception, proxy_candidate: str) -> bool:
    if proxy_candidate == DIRECT_PROXY_SENTINEL:
        return isinstance(exc, (requests.exceptions.ConnectionError, requests.exceptions.Timeout))
    return is_proxy_connection_error(exc)


def build_mail_fetch_error(exc: Exception, proxy_url: str = '', operation: str = '获取邮件',
                           legacy_code: str = '', legacy_message: str = '',
                           legacy_type: str = '', legacy_status: Optional[int] = None) -> Dict[str, Any]:
    """把代理、网络和超时异常转换成前端可直接展示的错误。"""
    error_type = type(exc).__name__
    raw_details = sanitize_error_details(str(exc)).strip()
    details_lower = raw_details.lower()
    proxy_configured = bool(str(proxy_url or '').strip())
    proxy_failures = getattr(exc, 'proxy_failures', None) or []
    last_proxy_attempt = proxy_failures[-1] if proxy_failures else {}
    proxy_route_available = proxy_configured and last_proxy_attempt.get('proxy', True) is not False
    proxy_related = (
        isinstance(exc, requests.exceptions.ProxyError)
        or any(marker in details_lower for marker in ('proxy', 'socks', 'tunnel connection failed'))
        or (proxy_route_available and is_proxy_connection_error(exc))
    )
    timeout_related = (
        isinstance(exc, (requests.exceptions.Timeout, TimeoutError, socket.timeout))
        or any(marker in details_lower for marker in ('timed out', 'timeout', '超时'))
    )
    tls_related = isinstance(exc, requests.exceptions.SSLError) or any(
        marker in details_lower for marker in ('ssl', 'tls', 'certificate verify failed')
    )
    connection_related = (
        isinstance(exc, (requests.exceptions.ConnectionError, socket.gaierror, ConnectionError))
        or any(marker in details_lower for marker in (
            'connection refused',
            'connection reset',
            'host unreachable',
            'name or service not known',
            'temporary failure in name resolution',
            'network is unreachable',
        ))
    )

    if proxy_related:
        reason_code = 'MAIL_PROXY_FAILED'
        category = 'proxy'
        status = 502
        message = '代理连接失败：无法通过当前代理访问邮件服务，请检查代理地址、端口、认证信息和回退代理设置'
    elif timeout_related:
        reason_code = 'MAIL_NETWORK_TIMEOUT'
        category = 'network'
        status = 504
        message = '网络连接超时：邮件服务未在规定时间内响应，请检查网络、代理和服务地址'
    elif tls_related:
        reason_code = 'MAIL_TLS_FAILED'
        category = 'network'
        status = 502
        message = 'TLS/SSL 连接失败：请检查邮件服务地址、端口和系统证书'
    elif connection_related:
        reason_code = 'MAIL_NETWORK_FAILED'
        category = 'network'
        status = 502
        message = '网络连接失败：无法连接邮件服务，请检查 DNS、防火墙、代理和服务地址'
    else:
        reason_code = 'MAIL_FETCH_EXCEPTION'
        category = 'mail'
        status = 500
        message = legacy_message or f'{operation}失败，请查看详细错误信息'

    if proxy_failures:
        error_details: Any = {
            'exception': raw_details,
            'proxy_attempts': proxy_failures,
        }
    else:
        error_details = raw_details

    payload = build_error_payload(
        legacy_code or reason_code,
        message,
        legacy_type or error_type,
        legacy_status if legacy_status is not None else status,
        error_details,
    )
    payload['reason_code'] = reason_code
    payload['category'] = category
    payload['proxy_configured'] = proxy_configured
    payload['retryable'] = category in {'proxy', 'network'}
    return payload


def format_proxy_for_log(proxy_value: Any) -> str:
    """控制台/日志用代理展示：保留用户名（Resin Platform.Account），隐藏密码。"""
    value = str(proxy_value or '').strip()
    if not value:
        return '直连(未配置应用代理)'
    if value == DIRECT_PROXY_SENTINEL or value.lower() in ('direct', '直连'):
        return 'direct'
    parsed = urlparse(value)
    if not parsed.scheme or not parsed.hostname:
        return sanitize_error_details(value)
    host = parsed.hostname
    if ':' in host and not host.startswith('['):
        host = f'[{host}]'
    try:
        port = parsed.port
    except ValueError:
        port = None
    if port is not None:
        host = f'{host}:{port}'
    username = unquote(parsed.username) if parsed.username else None
    if username is not None:
        if parsed.password is not None:
            host = f'{username}:***@{host}'
        else:
            host = f'{username}@{host}'
    return f'{parsed.scheme}://{host}'


def parse_resin_proxy_identity(proxy_value: Any) -> tuple[str, str]:
    """按 Resin V1 规则从代理 URL 用户名解析 Platform / Account（第一个 '.' 分割）。"""
    value = str(proxy_value or '').strip()
    if not value or value == DIRECT_PROXY_SENTINEL:
        return '', ''
    parsed = urlparse(value)
    username = unquote(parsed.username) if parsed.username else ''
    if not username:
        return '', ''
    if '.' in username:
        platform, account = username.split('.', 1)
        return platform, account
    return username, ''


def log_outbound_proxy_usage(context: str, proxy_value: Any = '', *, label: str = '') -> None:
    """记录本次实际使用的代理（受 LOG_LEVEL 控制，默认 INFO 可见）。"""
    display = format_proxy_for_log(proxy_value)
    suffix = f' ({label})' if label else ''
    platform, account = parse_resin_proxy_identity(proxy_value)
    identity = ''
    if platform or account:
        identity = f' | Resin身份 Platform={platform or "(空)"} Account={account or "(空-无粘性租约)"}'
    message = f'[代理] {context}{suffix}: {display}{identity}'
    try:
        app.logger.info(message)
    except Exception:
        pass


def build_request_kwargs_for_proxy(kwargs: Dict[str, Any], proxy_candidate: str) -> Dict[str, Any]:
    request_kwargs = dict(kwargs)
    if proxy_candidate == DIRECT_PROXY_SENTINEL:
        request_kwargs['proxies'] = build_direct_proxies()
        return request_kwargs

    proxies = build_proxies(proxy_candidate)
    if proxies:
        request_kwargs['proxies'] = proxies
    return request_kwargs


def request_with_proxy_failover(method: str, url: str, *, proxy_url: str = None,
                                fallback_proxy_urls: Optional[List[str]] = None, **kwargs):
    candidates = get_proxy_failover_candidates(proxy_url or '', fallback_proxy_urls)
    if not candidates:
        log_outbound_proxy_usage(f'{method.upper()} {url}', '')
        return requests.request(method, url, **kwargs)

    last_exc = None
    proxy_failures = []
    for index, (label, candidate) in enumerate(candidates):
        log_outbound_proxy_usage(f'{method.upper()} {url}', candidate, label=label)
        request_kwargs = build_request_kwargs_for_proxy(kwargs, candidate)
        try:
            response = requests.request(method, url, **request_kwargs)
            if index > 0:
                app.logger.warning(
                    "Proxy candidate %s succeeded for %s %s after previous failures",
                    label,
                    method.upper(),
                    url,
                )
            return response
        except Exception as exc:
            last_exc = exc
            proxy_failures.append({
                'candidate': label,
                'proxy': candidate != DIRECT_PROXY_SENTINEL,
                'type': type(exc).__name__,
                'details': sanitize_error_details(str(exc)),
            })
            try:
                exc.proxy_failures = list(proxy_failures)
            except Exception:
                pass
            if index == len(candidates) - 1 or not should_retry_next_proxy(exc, candidate):
                raise
            app.logger.warning(
                "Proxy candidate %s failed for %s %s: %s",
                label,
                method.upper(),
                url,
                sanitize_error_details(str(exc)),
            )

    if last_exc:
        raise last_exc
    raise RuntimeError(f"请求失败: {method.upper()} {url}")


def post_with_proxy_fallback(url: str, *, proxy_url: str = None,
                             fallback_proxy_urls: Optional[List[str]] = None, **kwargs):
    return request_with_proxy_failover(
        'post',
        url,
        proxy_url=proxy_url,
        fallback_proxy_urls=fallback_proxy_urls,
        **kwargs
    )


GRAPH_DEFAULT_TOKEN_SCOPE = "https://graph.microsoft.com/.default"


def build_graph_refresh_scope(graph_scopes: List[str]) -> str:
    scopes = [scope for scope in graph_scopes if scope]
    if 'offline_access' in OAUTH_SCOPES:
        scopes.append('offline_access')
    return ' '.join(scopes)


def get_graph_token_scope_candidates(include_original_scope_fallback: bool = False) -> List[tuple[str, str]]:
    configured_graph_scopes = [
        scope for scope in OAUTH_GRAPH_SCOPES
        if str(scope or '').startswith('https://graph.microsoft.com/')
    ]
    read_graph_scopes = [
        scope for scope in configured_graph_scopes
        if scope not in {
            'https://graph.microsoft.com/Mail.ReadWrite',
            'https://graph.microsoft.com/Mail.Send',
        }
    ]
    raw_candidates = [
        ('configured', build_graph_refresh_scope(configured_graph_scopes)),
        ('read', build_graph_refresh_scope(read_graph_scopes)),
        ('default', GRAPH_DEFAULT_TOKEN_SCOPE),
    ]
    if include_original_scope_fallback:
        raw_candidates.append(('original', ''))

    candidates = []
    seen_scopes = set()
    for label, scope in raw_candidates:
        if scope in seen_scopes:
            continue
        seen_scopes.add(scope)
        candidates.append((label, scope))
    return candidates


def is_graph_token_scope_retryable_response(response) -> bool:
    if response.status_code not in {400, 401, 403}:
        return False
    details = get_response_details(response)
    if isinstance(details, dict):
        error_code = str(details.get('error') or '').strip().lower()
        details_text = json.dumps(details, ensure_ascii=True).lower()
    else:
        error_code = ''
        details_text = str(details or '').lower()

    if error_code in {'invalid_scope', 'consent_required', 'interaction_required'}:
        return True
    return any(marker in details_text for marker in (
        'aadsts90023',
        'aadsts70000',
        'aadsts70011',
        'no applicable permissions',
        'requested are unauthorized or expired',
        'consent',
        'invalid scope',
    ))


def request_graph_token_response(client_id: str, refresh_token: str, proxy_url: str = None,
                                 fallback_proxy_urls: Optional[List[str]] = None,
                                 include_original_scope_fallback: bool = False):
    """请求 Graph token，优先使用授权时的显式委托 scope，避免 .default 依赖应用预配置权限。"""
    last_response = None
    candidates = get_graph_token_scope_candidates(include_original_scope_fallback)
    for index, (_label, scope) in enumerate(candidates):
        data = {
            "client_id": client_id,
            "grant_type": "refresh_token",
            "refresh_token": refresh_token,
        }
        if scope:
            data["scope"] = scope

        response = post_with_proxy_fallback(
            TOKEN_URL_GRAPH,
            data=data,
            timeout=HTTP_REQUEST_TIMEOUT,
            proxy_url=proxy_url,
            fallback_proxy_urls=fallback_proxy_urls,
        )
        last_response = response
        if response.status_code == 200:
            return response
        if index == len(candidates) - 1 or not is_graph_token_scope_retryable_response(response):
            return response

    return last_response


def get_with_proxy_fallback(url: str, *, proxy_url: str = None,
                            fallback_proxy_urls: Optional[List[str]] = None, **kwargs):
    return request_with_proxy_failover(
        'get',
        url,
        proxy_url=proxy_url,
        fallback_proxy_urls=fallback_proxy_urls,
        **kwargs
    )


@contextmanager
def proxy_socket_context(proxy_url: str):
    if not proxy_url or not socks:
        log_outbound_proxy_usage('IMAP socket', proxy_url or '')
        yield
        return

    parsed = urlparse(proxy_url)
    scheme = (parsed.scheme or '').lower()
    proxy_type_map = {
        'socks5': socks.SOCKS5,
        'socks5h': socks.SOCKS5,
        'socks4': socks.SOCKS4,
        'http': socks.HTTP,
        'https': socks.HTTP,
    }
    proxy_type = proxy_type_map.get(scheme)
    if not proxy_type or not parsed.hostname or not parsed.port:
        log_outbound_proxy_usage('IMAP socket(无效代理,回退直连)', proxy_url)
        yield
        return

    username = unquote(parsed.username) if parsed.username else None
    # 区分「无密码字段」与「空密码」：password 可能是 ''
    password = unquote(parsed.password) if parsed.password is not None else None
    username, password = resolve_socks_proxy_auth(username, password)
    rdns = scheme == 'socks5h'
    log_outbound_proxy_usage('IMAP socket', proxy_url)

    with proxy_socket_lock:
        original_socket = socket.socket
        try:
            socks.set_default_proxy(
                proxy_type,
                parsed.hostname,
                parsed.port,
                username=username,
                password=password,
                rdns=rdns
            )
            socket.socket = socks.socksocket
            yield
        finally:
            socket.socket = original_socket
            socks.set_default_proxy()


def get_access_token_graph_result(client_id: str, refresh_token: str, proxy_url: str = None,
                                  fallback_proxy_urls: Optional[List[str]] = None) -> Dict[str, Any]:
    """获取 Graph API access_token（包含错误详情）"""
    try:
        res = request_graph_token_response(
            client_id,
            refresh_token,
            proxy_url,
            fallback_proxy_urls,
        )

        if res.status_code != 200:
            details = get_response_details(res)
            return {
                "success": False,
                "error": build_error_payload(
                    "GRAPH_TOKEN_FAILED",
                    "获取访问令牌失败",
                    "GraphAPIError",
                    res.status_code,
                    details
                )
            }

        payload = res.json()
        access_token = payload.get("access_token")
        if not access_token:
            return {
                "success": False,
                "error": build_error_payload(
                    "GRAPH_TOKEN_MISSING",
                    "获取访问令牌失败",
                    "GraphAPIError",
                    res.status_code,
                    payload
                )
            }

        return {"success": True, "access_token": access_token}
    except Exception as exc:
        return {
            "success": False,
            "error": build_mail_fetch_error(
                exc,
                proxy_url,
                '获取访问令牌',
                legacy_code='GRAPH_TOKEN_EXCEPTION',
                legacy_message='获取访问令牌失败',
                legacy_status=500,
            )
        }


def get_access_token_graph(client_id: str, refresh_token: str, proxy_url: str = None,
                           fallback_proxy_urls: Optional[List[str]] = None) -> Optional[str]:
    """获取 Graph API access_token"""
    result = get_access_token_graph_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if result.get("success"):
        return result.get("access_token")
    return None


def get_emails_graph(client_id: str, refresh_token: str, folder: str = 'inbox', skip: int = 0,
                     top: int = 20, proxy_url: str = None,
                     fallback_proxy_urls: Optional[List[str]] = None,
                     folder_id: Optional[str] = None) -> Dict[str, Any]:
    """使用 Graph API 获取邮件列表（支持分页和文件夹选择）"""
    token_result = get_access_token_graph_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not token_result.get("success"):
        return {"success": False, "error": token_result.get("error")}

    access_token = token_result.get("access_token")

    try:
        # 根据文件夹类型选择 API 端点
        # 使用 Well-known folder names，这些是 Microsoft Graph API 的标准文件夹名称
        # folder_id 优先：按 Graph 文件夹 id 直达，不再回落到 inbox
        explicit_folder_id = str(folder_id or '').strip()
        if explicit_folder_id:
            folder_segment = quote(explicit_folder_id, safe='')
        else:
            folder_map = {
                'inbox': 'inbox',
                'junkemail': 'junkemail',  # 垃圾邮件的标准名称
                'deleteditems': 'deleteditems',  # 已删除邮件的标准名称
                'trash': 'deleteditems'  # 垃圾箱的别名
            }
            folder_segment = folder_map.get(str(folder or '').lower(), 'inbox')

        url = f"https://graph.microsoft.com/v1.0/me/mailFolders/{folder_segment}/messages"
        params = {
            "$top": top,
            "$skip": skip,
            "$select": "id,internetMessageId,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,flag,hasAttachments,body,bodyPreview",
            "$orderby": "receivedDateTime desc"
        }
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Prefer": "outlook.body-content-type='html'"
        }

        res = get_with_proxy_fallback(
            url,
            headers=headers,
            params=params,
            timeout=max(HTTP_REQUEST_TIMEOUT, 60),
            proxy_url=proxy_url,
            fallback_proxy_urls=fallback_proxy_urls,
        )

        if res.status_code != 200:
            details = get_response_details(res)
            return {
                "success": False,
                "error": build_error_payload(
                    "EMAIL_FETCH_FAILED",
                    "获取邮件失败，请检查账号配置",
                    "GraphAPIError",
                    res.status_code,
                    details
                )
            }

        return {"success": True, "emails": res.json().get("value", [])}
    except Exception as exc:
        return {
            "success": False,
            "error": build_mail_fetch_error(
                exc,
                proxy_url,
                '获取邮件',
                legacy_code='EMAIL_FETCH_FAILED',
                legacy_message='获取邮件失败，请检查账号配置',
                legacy_status=500,
            )
        }


def get_raw_email_graph(client_id: str, refresh_token: str, message_id: str, proxy_url: str = None,
                        fallback_proxy_urls: Optional[List[str]] = None) -> Optional[bytes]:
    """使用 Graph API 获取原始 MIME 邮件源码。"""
    access_token = get_access_token_graph(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return None

    try:
        url = f"https://graph.microsoft.com/v1.0/me/messages/{message_id}/$value"
        headers = {
            "Authorization": f"Bearer {access_token}",
        }
        res = get_with_proxy_fallback(
            url,
            headers=headers,
            timeout=HTTP_REQUEST_TIMEOUT,
            proxy_url=proxy_url,
            fallback_proxy_urls=fallback_proxy_urls,
        )
        if res.status_code != 200:
            return None
        return res.content
    except Exception:
        return None


def get_email_detail_graph_result(client_id: str, refresh_token: str, message_id: str, proxy_url: str = None,
                                  fallback_proxy_urls: Optional[List[str]] = None,
                                  folder_scope: Optional[str] = None) -> Dict[str, Any]:
    """使用 Graph API 获取邮件详情（包含结构化错误）"""
    token_result = get_access_token_graph_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not token_result.get('success'):
        return {'success': False, 'error': token_result.get('error')}

    access_token = token_result.get('access_token')
    try:
        folder_name = str(folder_scope or '').strip().lower()
        if folder_name:
            if folder_name not in {'inbox', 'junkemail'}:
                return {
                    'success': False,
                    'error': build_error_payload(
                        'EMAIL_DETAIL_FETCH_FAILED',
                        '分享链接仅支持访问收件箱或垃圾邮件',
                        'ValidationError',
                        400,
                        '',
                    ),
                }
            url = (
                'https://graph.microsoft.com/v1.0/me/mailFolders/'
                f"{url_quote(folder_name, safe='')}/messages/{url_quote(str(message_id), safe='')}"
            )
        else:
            # Preserve the existing mailbox-wide path for non-share callers.
            url = f"https://graph.microsoft.com/v1.0/me/messages/{message_id}"
        params = {
            "$select": "id,internetMessageId,subject,from,replyTo,toRecipients,ccRecipients,receivedDateTime,isRead,flag,hasAttachments,body,bodyPreview,internetMessageHeaders"
        }
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Prefer": "outlook.body-content-type='html'"
        }

        res = get_with_proxy_fallback(
            url,
            headers=headers,
            params=params,
            timeout=HTTP_REQUEST_TIMEOUT,
            proxy_url=proxy_url,
            fallback_proxy_urls=fallback_proxy_urls,
        )

        if res.status_code != 200:
            details = get_response_details(res)
            return {
                'success': False,
                'error': build_error_payload(
                    'EMAIL_DETAIL_FETCH_FAILED',
                    '获取邮件详情失败',
                    'GraphAPIError',
                    res.status_code,
                    details,
                ),
            }

        return {'success': True, 'detail': res.json()}
    except Exception as exc:
        return {
            'success': False,
            'error': build_mail_fetch_error(
                exc,
                proxy_url,
                '获取邮件详情',
                legacy_code='EMAIL_DETAIL_FETCH_FAILED',
                legacy_message='获取邮件详情失败',
                legacy_status=500,
            ),
        }


def get_email_detail_graph(client_id: str, refresh_token: str, message_id: str, proxy_url: str = None,
                           fallback_proxy_urls: Optional[List[str]] = None) -> Optional[Dict]:
    """使用 Graph API 获取邮件详情"""
    result = get_email_detail_graph_result(
        client_id, refresh_token, message_id, proxy_url, fallback_proxy_urls
    )
    if result.get('success'):
        return result.get('detail')
    return None


def mark_emails_read_graph_result(client_id: str, refresh_token: str, message_ids: List[str],
                                  proxy_url: str = None,
                                  fallback_proxy_urls: Optional[List[str]] = None,
                                  is_read: bool = True) -> Dict[str, Any]:
    """使用 Graph API 批量标记邮件已读/未读。"""
    normalized_ids = [str(message_id or '').strip() for message_id in (message_ids or []) if str(message_id or '').strip()]
    if not normalized_ids:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': 0,
            'updated_ids': [],
            'errors': ['message_ids 不能为空'],
        }

    token_result = get_access_token_graph_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not token_result.get('success'):
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(normalized_ids),
            'updated_ids': [],
            'errors': [token_result.get('error')],
        }

    access_token = token_result.get('access_token')
    headers = {
        'Authorization': f'Bearer {access_token}',
        'Content-Type': 'application/json',
    }
    target_is_read = bool(is_read)
    action_label = '已读' if target_is_read else '未读'

    batch_size = 20
    updated_ids: List[str] = []
    errors: List[Any] = []

    for index in range(0, len(normalized_ids), batch_size):
        batch = normalized_ids[index:index + batch_size]
        batch_requests = []
        for batch_index, message_id in enumerate(batch):
            batch_requests.append({
                'id': str(batch_index),
                'method': 'PATCH',
                'url': f'/me/messages/{quote(message_id, safe="")}',
                'headers': {
                    'Content-Type': 'application/json',
                },
                'body': {
                    'isRead': target_is_read,
                },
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
                    'EMAIL_MARK_READ_FAILED',
                    f'标记邮件{action_label}失败',
                    type(exc).__name__,
                    500,
                    str(exc)
                )
            } for message_id in batch)
            continue

        if response.status_code != 200:
            error_payload = build_error_payload(
                'EMAIL_MARK_READ_FAILED',
                f'标记邮件{action_label}失败',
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
            if status_code in {200, 202, 204}:
                updated_ids.append(message_id)
                continue

            error_body = item.get('body') if item else ''
            errors.append({
                'id': message_id,
                'error': build_error_payload(
                    'EMAIL_MARK_READ_FAILED',
                    f'标记邮件{action_label}失败',
                    'GraphAPIError',
                    status_code or 500,
                    error_body or '批处理返回空响应'
                )
            })

    success_count = len(updated_ids)
    failed_count = len(normalized_ids) - success_count
    return {
        'success': failed_count == 0,
        'success_count': success_count,
        'failed_count': failed_count,
        'updated_ids': updated_ids,
        'is_read': target_is_read,
        'errors': errors,
    }


def coerce_graph_is_flagged(flag_value: Any) -> bool:
    if isinstance(flag_value, dict):
        status = str(flag_value.get('flagStatus') or '').strip().lower()
        return status == 'flagged'
    return False


def mark_emails_flag_graph_result(client_id: str, refresh_token: str, message_ids: List[str],
                                  flagged: bool = True, proxy_url: str = None,
                                  fallback_proxy_urls: Optional[List[str]] = None) -> Dict[str, Any]:
    """使用 Graph API 批量标记/取消 Flag。"""
    normalized_ids = [str(message_id or '').strip() for message_id in (message_ids or []) if str(message_id or '').strip()]
    if not normalized_ids:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': 0,
            'updated_ids': [],
            'errors': ['message_ids 不能为空'],
        }

    token_result = get_access_token_graph_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not token_result.get('success'):
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(normalized_ids),
            'updated_ids': [],
            'errors': [token_result.get('error')],
        }

    access_token = token_result.get('access_token')
    headers = {
        'Authorization': f'Bearer {access_token}',
        'Content-Type': 'application/json',
    }
    flag_status = 'flagged' if flagged else 'notFlagged'
    batch_size = 20
    updated_ids: List[str] = []
    errors: List[Any] = []

    for index in range(0, len(normalized_ids), batch_size):
        batch = normalized_ids[index:index + batch_size]
        batch_requests = []
        for batch_index, message_id in enumerate(batch):
            batch_requests.append({
                'id': str(batch_index),
                'method': 'PATCH',
                'url': f'/me/messages/{quote(message_id, safe="")}',
                'headers': {
                    'Content-Type': 'application/json',
                },
                'body': {
                    'flag': {
                        'flagStatus': flag_status,
                    },
                },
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
                    'EMAIL_MARK_FLAG_FAILED',
                    '标记邮件 Flag 失败',
                    type(exc).__name__,
                    500,
                    str(exc)
                )
            } for message_id in batch)
            continue

        if response.status_code != 200:
            error_payload = build_error_payload(
                'EMAIL_MARK_FLAG_FAILED',
                '标记邮件 Flag 失败',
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
            if status_code in {200, 202, 204}:
                updated_ids.append(message_id)
                continue

            error_body = item.get('body') if item else ''
            errors.append({
                'id': message_id,
                'error': build_error_payload(
                    'EMAIL_MARK_FLAG_FAILED',
                    '标记邮件 Flag 失败',
                    'GraphAPIError',
                    status_code or 500,
                    error_body or '批处理返回空响应'
                )
            })

    success_count = len(updated_ids)
    failed_count = len(normalized_ids) - success_count
    return {
        'success': failed_count == 0,
        'success_count': success_count,
        'failed_count': failed_count,
        'updated_ids': updated_ids,
        'flagged': bool(flagged),
        'errors': errors,
    }


def get_email_attachments_graph(client_id: str, refresh_token: str, message_id: str, proxy_url: str = None,
                                fallback_proxy_urls: Optional[List[str]] = None) -> Optional[List[Dict[str, Any]]]:
    """使用 Graph API 获取邮件附件列表"""
    access_token = get_access_token_graph(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return None

    try:
        url = f"https://graph.microsoft.com/v1.0/me/messages/{message_id}/attachments"
        headers = {
            "Authorization": f"Bearer {access_token}",
        }
        # contentId 属于 fileAttachment 派生类型，需用类型限定名才能 $select
        params = {
            "$select": "id,name,contentType,size,isInline,microsoft.graph.fileAttachment/contentId"
        }

        res = get_with_proxy_fallback(
            url,
            headers=headers,
            params=params,
            timeout=HTTP_REQUEST_TIMEOUT,
            proxy_url=proxy_url,
            fallback_proxy_urls=fallback_proxy_urls,
        )

        if res.status_code != 200:
            return None

        attachments = []
        for index, item in enumerate(res.json().get("value", []), start=1):
            attachments.append({
                "id": item.get("id", ""),
                "name": sanitize_attachment_filename(item.get("name", ""), f"attachment-{index}"),
                "content_type": item.get("contentType", "application/octet-stream") or "application/octet-stream",
                "size": int(item.get("size", 0) or 0),
                "is_inline": bool(item.get("isInline", False)),
                "content_id": str(item.get("contentId", "") or "").strip("<>"),
            })

        return attachments
    except Exception:
        return None


def download_email_attachment_graph_result(client_id: str, refresh_token: str, message_id: str, attachment_id: str,
                                           proxy_url: str = None,
                                           fallback_proxy_urls: Optional[List[str]] = None) -> Dict[str, Any]:
    """使用 Graph API 下载邮件附件"""
    token_result = get_access_token_graph_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not token_result.get("success"):
        return {"success": False, "error": token_result.get("error")}

    access_token = token_result.get("access_token")
    headers = {
        "Authorization": f"Bearer {access_token}",
    }

    try:
        metadata_url = f"https://graph.microsoft.com/v1.0/me/messages/{message_id}/attachments/{attachment_id}"
        metadata_res = get_with_proxy_fallback(
            metadata_url,
            headers=headers,
            timeout=HTTP_REQUEST_TIMEOUT,
            proxy_url=proxy_url,
            fallback_proxy_urls=fallback_proxy_urls,
        )
        if metadata_res.status_code != 200:
            return {
                "success": False,
                "error": build_error_payload(
                    "ATTACHMENT_FETCH_FAILED",
                    "获取附件失败",
                    "GraphAPIError",
                    metadata_res.status_code,
                    get_response_details(metadata_res)
                )
            }

        metadata = metadata_res.json()
        raw_content = metadata.get("contentBytes")
        if raw_content:
            try:
                content = base64.b64decode(raw_content)
            except Exception as exc:
                return {
                    "success": False,
                    "error": build_error_payload(
                        "ATTACHMENT_DECODE_FAILED",
                        "解析附件内容失败",
                        type(exc).__name__,
                        500,
                        str(exc)
                    )
                }
        else:
            content_url = f"{metadata_url}/$value"
            content_res = get_with_proxy_fallback(
                content_url,
                headers=headers,
                timeout=HTTP_REQUEST_TIMEOUT,
                proxy_url=proxy_url,
                fallback_proxy_urls=fallback_proxy_urls,
            )
            if content_res.status_code != 200:
                return {
                    "success": False,
                    "error": build_error_payload(
                        "ATTACHMENT_FETCH_FAILED",
                        "获取附件失败",
                        "GraphAPIError",
                        content_res.status_code,
                        get_response_details(content_res)
                    )
                }
            content = content_res.content

        return {
            "success": True,
            "filename": sanitize_attachment_filename(metadata.get("name", ""), "attachment"),
            "content_type": metadata.get("contentType", "application/octet-stream") or "application/octet-stream",
            "content": content,
        }
    except Exception as exc:
        return {
            "success": False,
            "error": build_error_payload(
                "ATTACHMENT_FETCH_FAILED",
                "获取附件失败",
                type(exc).__name__,
                500,
                str(exc)
            )
        }


# ==================== IMAP 方式 ====================

IMAP_TOKEN_SCOPE = "https://outlook.office.com/IMAP.AccessAsUser.All offline_access"


def request_imap_token_response(client_id: str, refresh_token: str, proxy_url: str = None,
                                fallback_proxy_urls: Optional[List[str]] = None):
    return post_with_proxy_fallback(
        TOKEN_URL_IMAP,
        data={
            "client_id": client_id,
            "grant_type": "refresh_token",
            "refresh_token": refresh_token,
            "scope": IMAP_TOKEN_SCOPE
        },
        timeout=HTTP_REQUEST_TIMEOUT,
        proxy_url=proxy_url,
        fallback_proxy_urls=fallback_proxy_urls,
    )


def get_access_token_imap_result(client_id: str, refresh_token: str, proxy_url: str = None,
                                 fallback_proxy_urls: Optional[List[str]] = None) -> Dict[str, Any]:
    """获取 IMAP access_token（包含错误详情）"""
    try:
        res = request_imap_token_response(client_id, refresh_token, proxy_url, fallback_proxy_urls)

        if res.status_code != 200:
            details = get_response_details(res)
            return {
                "success": False,
                "error": build_error_payload(
                    "IMAP_TOKEN_FAILED",
                    "获取访问令牌失败",
                    "IMAPError",
                    res.status_code,
                    details
                )
            }

        payload = res.json()
        access_token = payload.get("access_token")
        if not access_token:
            return {
                "success": False,
                "error": build_error_payload(
                    "IMAP_TOKEN_MISSING",
                    "获取访问令牌失败",
                    "IMAPError",
                    res.status_code,
                    payload
                )
            }

        return {"success": True, "access_token": access_token}
    except Exception as exc:
        return {
            "success": False,
            "error": build_mail_fetch_error(
                exc,
                proxy_url,
                '获取 IMAP 访问令牌',
                legacy_code='IMAP_TOKEN_EXCEPTION',
                legacy_message='获取访问令牌失败',
                legacy_status=500,
            )
        }


def get_access_token_imap(client_id: str, refresh_token: str, proxy_url: str = None,
                          fallback_proxy_urls: Optional[List[str]] = None) -> Optional[str]:
    """获取 IMAP access_token"""
    result = get_access_token_imap_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if result.get("success"):
        return result.get("access_token")
    return None


def get_emails_imap(account: str, client_id: str, refresh_token: str, folder: str = 'inbox', skip: int = 0,
                    top: int = 20, proxy_url: str = None,
                    fallback_proxy_urls: Optional[List[str]] = None) -> Dict[str, Any]:
    """使用 IMAP 获取邮件列表（支持分页和文件夹选择）- 默认使用新版服务器"""
    return get_emails_imap_with_server(
        account,
        client_id,
        refresh_token,
        folder,
        skip,
        top,
        IMAP_SERVER_NEW,
        proxy_url,
        fallback_proxy_urls,
    )


def get_emails_imap_with_server(account: str, client_id: str, refresh_token: str, folder: str = 'inbox',
                                skip: int = 0, top: int = 20, server: str = IMAP_SERVER_NEW,
                                proxy_url: str = None,
                                fallback_proxy_urls: Optional[List[str]] = None,
                                mailbox: Optional[str] = None) -> Dict[str, Any]:
    """使用 IMAP 获取邮件列表（支持分页、文件夹选择和服务器选择）"""
    token_result = get_access_token_imap_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not token_result.get("success"):
        return {"success": False, "error": token_result.get("error")}

    access_token = token_result.get("access_token")

    connection = None
    try:
        with proxy_socket_context(proxy_url):
            connection = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT)
        auth_string = f"user={account}\1auth=Bearer {access_token}\1\1".encode('utf-8')
        connection.authenticate('XOAUTH2', lambda x: auth_string)

        selected_folder, folder_diagnostics = resolve_imap_folder(
            connection, 'outlook', folder, readonly=True, mailbox=mailbox
        )
        if not selected_folder:
            return {
                "success": False,
                "error": build_error_payload(
                    "EMAIL_FETCH_FAILED",
                    f"无法访问文件夹，请检查账号配置",
                    "IMAPSelectError",
                    500,
                    folder_diagnostics
                )
            }

        selected_exists = selected_imap_exists_count(folder_diagnostics)
        message_ids, search_mode, search_attempts = search_imap_message_ids(connection)

        def reopen_oauth_session():
            token = get_access_token_imap(client_id, refresh_token, proxy_url, fallback_proxy_urls)
            if not token:
                return None, 0
            reopened = None
            try:
                with proxy_socket_context(proxy_url):
                    reopened = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT)
                auth_value = f"user={account}\1auth=Bearer {token}\1\1".encode('utf-8')
                reopened.authenticate('XOAUTH2', lambda _unused: auth_value)
                selected_name, reopened_diagnostics = resolve_imap_folder(
                    reopened, 'outlook', folder, readonly=True, mailbox=mailbox
                )
                if not selected_name:
                    raise RuntimeError('select failed')
                return reopened, selected_imap_exists_count(reopened_diagnostics)
            except Exception:
                if reopened is not None:
                    close_imap_list_connection(reopened, discard=True)
                return None, 0

        connection, message_ids, search_mode = finalize_imap_search_ids(
            connection, message_ids, search_mode, search_attempts, selected_exists, reopen_oauth_session
        )
        if message_ids is None:
            return {
                "success": False,
                "error": build_error_payload(
                    "EMAIL_FETCH_FAILED",
                    "获取邮件失败，请检查账号配置",
                    "IMAPSearchError",
                    500,
                    {'attempts': search_attempts[:10]},
                )
            }
        if not message_ids:
            return {"success": True, "emails": []}

        # 计算分页范围。对外 ID 使用 UID，序列号只用于当前页寻址。
        total = len(message_ids)
        start_idx = max(0, total - skip - top)
        end_idx = total - skip

        if start_idx >= end_idx:
            return {"success": True, "emails": []}

        paged_ids = message_ids[start_idx:end_idx][::-1]  # 倒序，最新的在前

        emails = []
        for msg_id in paged_ids:
            try:
                status, msg_data, _fetch_attempts = fetch_listed_imap_message(
                    connection, msg_id, search_mode or 'uid'
                )
                if status != 'OK' or not msg_data:
                    continue
                raw_email, fetch_response_text = parse_imap_fetch_response(msg_data)
                if not raw_email:
                    continue
                internal_date = extract_imap_internaldate(fetch_response_text)
                msg = email.message_from_bytes(raw_email)
                emails.append({
                    'id': listed_imap_public_id(connection, msg_id, msg_data, search_mode or 'uid'),
                    'subject': decode_header_value(msg.get("Subject", "无主题")),
                    'from': decode_header_value(msg.get("From", "未知发件人")),
                    'to': decode_header_value(msg.get("To", "")),
                    'cc': decode_header_value(msg.get("Cc", "")),
                    'self_copy_header': decode_header_value(msg.get(SELF_COPY_HEADER, "")),
                    'date': internal_date or msg.get("Date", "未知时间"),
                    'id_mode': 'uid',
                    'internet_message_id': normalize_internet_message_id(msg.get('Message-ID')),
                    'is_read': bool(re.search(r'\\Seen\b', fetch_response_text, flags=re.IGNORECASE)),
                    'is_flagged': bool(re.search(r'\\Flagged\b', fetch_response_text, flags=re.IGNORECASE)),
                    **list_item_body_fields(msg),
                })
            except ImapMessageIdentityError:
                raise
            except Exception:
                continue

        emails.sort(key=lambda item: parse_email_datetime(item.get('date')) or datetime.min, reverse=True)
        return {"success": True, "emails": emails}
    except ImapMessageIdentityError as exc:
        return imap_identity_error_result(exc)
    except Exception as exc:
        return {
            "success": False,
            "error": build_mail_fetch_error(
                exc,
                proxy_url,
                '获取邮件',
                legacy_code='EMAIL_FETCH_FAILED',
                legacy_message='获取邮件失败，请检查账号配置',
                legacy_status=500,
            )
        }
    finally:
        close_imap_list_connection(connection)


def get_raw_email_imap(account: str, client_id: str, refresh_token: str, message_id: str,
                       folder: str = 'inbox', proxy_url: str = None,
                       fallback_proxy_urls: Optional[List[str]] = None,
                       preferred_id_mode: str = 'uid') -> Optional[bytes]:
    """使用 Outlook IMAP 获取原始 MIME 邮件源码。"""
    access_token = get_access_token_imap(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return None

    connection = None
    try:
        with proxy_socket_context(proxy_url):
            connection = imaplib.IMAP4_SSL(IMAP_SERVER_NEW, IMAP_PORT, timeout=IMAP_TIMEOUT)
        auth_string = f"user={account}\1auth=Bearer {access_token}\1\1".encode('utf-8')
        connection.authenticate('XOAUTH2', lambda x: auth_string)

        selected_folder, _ = resolve_imap_folder(connection, 'outlook', folder, readonly=True)
        if not selected_folder:
            return None

        status, msg_data, _fetch_mode, _fetch_attempts = fetch_imap_message(
            connection, message_id, '(RFC822)', preferred_mode=preferred_id_mode or 'uid'
        )
        if status != 'OK' or not msg_data:
            return None
        raw_email, _response_text = parse_imap_fetch_response(msg_data)
        return raw_email
    except ImapMessageIdentityError:
        raise
    except Exception:
        return None
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


EMAIL_DETAIL_IMAP_MAX_ATTEMPTS = 2
EMAIL_DETAIL_IMAP_RETRY_DELAY_SECONDS = 0.4


def is_retryable_email_detail_error(error_payload: Any) -> bool:
    """仅对代理/网络/超时等传输类错误允许详情重试。"""
    if not isinstance(error_payload, dict):
        return False
    if error_payload.get('retryable') is True:
        return True
    if str(error_payload.get('category') or '').strip().lower() in {'proxy', 'network'}:
        return True

    reason_code = str(error_payload.get('reason_code') or '').strip()
    if reason_code in {
        'MAIL_PROXY_FAILED',
        'MAIL_NETWORK_TIMEOUT',
        'MAIL_TLS_FAILED',
        'MAIL_NETWORK_FAILED',
    }:
        return True

    code = str(error_payload.get('code') or '').strip()
    if code in {'IMAP_CONNECT_FAILED', 'EMAIL_DETAIL_CONNECT_FAILED'}:
        return True

    error_type = str(error_payload.get('type') or '').strip()
    return error_type in {
        'ProxyError',
        'ConnectionError',
        'ConnectTimeout',
        'ReadTimeout',
        'Timeout',
        'TimeoutError',
        'SSLError',
        'OSError',
        'socket.timeout',
        'gaierror',
    }


def annotate_email_detail_retry(error_payload: Any, attempts: int, retried: bool) -> Any:
    if not isinstance(error_payload, dict):
        return error_payload
    annotated = dict(error_payload)
    annotated['attempts'] = attempts
    annotated['retried'] = bool(retried)
    return annotated


def _get_email_detail_imap_result_once(account: str, client_id: str, refresh_token: str, message_id: str,
                                       folder: str = 'inbox', proxy_url: str = None,
                                       fallback_proxy_urls: Optional[List[str]] = None,
                                       preferred_id_mode: str = 'uid') -> Dict[str, Any]:
    """单次 IMAP 详情获取（不含重试）。"""
    token_result = get_access_token_imap_result(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not token_result.get('success'):
        return {'success': False, 'error': token_result.get('error')}

    access_token = token_result.get('access_token')
    connection = None
    try:
        with proxy_socket_context(proxy_url):
            connection = imaplib.IMAP4_SSL(IMAP_SERVER_NEW, IMAP_PORT, timeout=IMAP_TIMEOUT)
        auth_string = f"user={account}\1auth=Bearer {access_token}\1\1".encode('utf-8')
        try:
            connection.authenticate('XOAUTH2', lambda x: auth_string)
        except imaplib.IMAP4.error as exc:
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_AUTH_FAILED',
                    sanitize_error_details(str(exc)) or 'IMAP 认证失败',
                    'IMAPAuthError',
                    401,
                    '',
                ),
            }

        selected_folder, folder_diagnostics = resolve_imap_folder(
            connection, 'outlook', folder, readonly=True
        )
        if not selected_folder:
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_FOLDER_NOT_FOUND',
                    'IMAP 文件夹不存在或无权访问',
                    'IMAPSelectError',
                    400,
                    folder_diagnostics,
                ),
            }

        preferred_mode = str(preferred_id_mode or 'uid').strip().lower()
        if preferred_mode not in {'uid', 'sequence'}:
            preferred_mode = 'uid'
        status, msg_data, _fetch_mode, _fetch_attempts = fetch_imap_message(
            connection,
            message_id,
            '(RFC822)',
            preferred_mode=preferred_mode
        )
        if status != 'OK' or not msg_data:
            return {
                'success': False,
                'error': build_error_payload(
                    'EMAIL_DETAIL_FETCH_FAILED',
                    '获取邮件详情失败',
                    'IMAPFetchError',
                    502,
                    {
                        'status': status,
                        'folder': selected_folder,
                        'message_id': str(message_id),
                        'preferred_id_mode': preferred_mode,
                        'fetch_attempts': (_fetch_attempts or [])[:10],
                    },
                ),
            }

        raw_email, fetch_response_text = parse_imap_fetch_response(msg_data)
        if not raw_email:
            return {
                'success': False,
                'error': build_error_payload(
                    'EMAIL_DETAIL_FETCH_FAILED',
                    '获取邮件详情失败',
                    'IMAPFetchError',
                    502,
                    {
                        'folder': selected_folder,
                        'message_id': str(message_id),
                        'preferred_id_mode': preferred_mode,
                        'fetch_attempts': (_fetch_attempts or [])[:10],
                    },
                ),
            }
        msg = email.message_from_bytes(raw_email)
        return {
            'success': True,
            'email': build_email_detail_from_message(
                msg,
                str(message_id),
                extract_imap_internaldate(fetch_response_text)
            ),
        }
    except ImapMessageIdentityError as exc:
        return imap_identity_error_result(exc)
    except Exception as exc:
        return {
            'success': False,
            'error': build_mail_fetch_error(
                exc,
                proxy_url,
                '获取邮件详情',
                legacy_code='EMAIL_DETAIL_FETCH_FAILED',
                legacy_message='获取邮件详情失败',
                legacy_status=500,
            ),
        }
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def get_email_detail_imap_result(account: str, client_id: str, refresh_token: str, message_id: str,
                                 folder: str = 'inbox', proxy_url: str = None,
                                 fallback_proxy_urls: Optional[List[str]] = None,
                                 preferred_id_mode: str = 'uid') -> Dict[str, Any]:
    """使用 IMAP 获取邮件详情（包含结构化错误；传输类失败会有限重试一次）。"""
    max_attempts = max(1, int(EMAIL_DETAIL_IMAP_MAX_ATTEMPTS or 1))
    last_result: Dict[str, Any] = {'success': False, 'error': '获取邮件详情失败'}
    attempt = 0

    for attempt in range(1, max_attempts + 1):
        result = _get_email_detail_imap_result_once(
            account,
            client_id,
            refresh_token,
            message_id,
            folder,
            proxy_url,
            fallback_proxy_urls,
            preferred_id_mode,
        )
        if result.get('success'):
            if attempt > 1:
                result = dict(result)
                result['retried'] = True
                result['attempts'] = attempt
            return result

        last_result = result
        error_payload = result.get('error')
        if attempt >= max_attempts or not is_retryable_email_detail_error(error_payload):
            break
        time.sleep(EMAIL_DETAIL_IMAP_RETRY_DELAY_SECONDS)

    if isinstance(last_result, dict) and last_result.get('error') is not None:
        annotated = dict(last_result)
        # attempt 记录实际执行次数；不可重试失败为 1，重试后仍失败为 max_attempts
        annotated['error'] = annotate_email_detail_retry(
            last_result.get('error'),
            max(1, attempt),
            bool(attempt > 1),
        )
        return annotated
    return last_result


def get_email_detail_imap(account: str, client_id: str, refresh_token: str, message_id: str,
                          folder: str = 'inbox', proxy_url: str = None,
                          fallback_proxy_urls: Optional[List[str]] = None,
                          preferred_id_mode: str = 'uid') -> Optional[Dict]:
    """使用 IMAP 获取邮件详情"""
    result = get_email_detail_imap_result(
        account,
        client_id,
        refresh_token,
        message_id,
        folder,
        proxy_url,
        fallback_proxy_urls,
        preferred_id_mode,
    )
    if result.get('success'):
        return result.get('email')
    return None


# ==================== 登录验证 ====================

def extract_imap_internaldate(fetch_metadata: Any) -> str:
    if isinstance(fetch_metadata, (bytes, bytearray)):
        metadata_text = fetch_metadata.decode('utf-8', errors='ignore')
    else:
        metadata_text = str(fetch_metadata or '')

    match = re.search(r'INTERNALDATE "([^"]+)"', metadata_text)
    if not match:
        return ''
    return match.group(1).strip()


def strip_html_content(html_text: str) -> str:
    if not html_text:
        return ''
    text = re.sub(r'(?is)<script.*?>.*?</script>', ' ', html_text)
    text = re.sub(r'(?is)<style.*?>.*?</style>', ' ', text)
    text = re.sub(r'(?s)<[^>]+>', ' ', text)
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def extract_text_and_html(msg) -> tuple[str, str]:
    text_part = ''
    html_part = ''

    def decode_part(part) -> str:
        try:
            payload = part.get_payload(decode=True)
            charset = part.get_content_charset() or 'utf-8'
            if isinstance(payload, (bytes, bytearray)):
                return payload.decode(charset, errors='replace')
            return str(payload) if payload is not None else ''
        except Exception:
            try:
                return str(part.get_payload())
            except Exception:
                return ''

    if msg.is_multipart():
        for part in msg.walk():
            disposition = str(part.get('Content-Disposition', '') or '').lower()
            if 'attachment' in disposition:
                continue
            content_type = (part.get_content_type() or '').lower()
            if content_type == 'text/plain' and not text_part:
                text_part = decode_part(part)
            elif content_type == 'text/html' and not html_part:
                html_part = decode_part(part)
            if text_part and html_part:
                break
    else:
        content_type = (msg.get_content_type() or '').lower()
        if content_type == 'text/html':
            html_part = decode_part(msg)
        else:
            text_part = decode_part(msg)

    return text_part or '', html_part or ''


def sanitize_attachment_filename(filename: str, fallback: str = 'attachment') -> str:
    decoded = decode_header_value(filename or '').strip()
    if not decoded:
        return fallback

    cleaned = re.sub(r'[\r\n]+', ' ', decoded).strip()
    cleaned = cleaned.replace('/', '_').replace('\\', '_')
    return cleaned or fallback


def extract_message_attachments(msg, include_content: bool = False) -> List[Dict[str, Any]]:
    attachments: List[Dict[str, Any]] = []
    attachment_number = 0

    if not msg.is_multipart():
        return attachments

    for part in msg.walk():
        if part.is_multipart():
            continue

        disposition = str(part.get('Content-Disposition', '') or '').lower()
        filename = part.get_filename() or part.get_param('name') or ''
        has_filename = bool(filename)
        content_id = str(part.get('Content-ID', '') or '').strip().strip('<>').strip()
        content_type = (part.get_content_type() or 'application/octet-stream').lower()
        is_attachment = 'attachment' in disposition
        is_inline = 'inline' in disposition
        is_image = content_type.startswith('image/')

        # 内联图片常只有 Content-ID，没有 attachment/inline disposition
        if not (is_attachment or is_inline or has_filename or content_id):
            continue
        if content_id and not (is_attachment or is_inline or has_filename or is_image):
            # 跳过纯正文相关的非图片 CID 部件（如 multipart 相关标记）
            if content_type.startswith('text/'):
                continue

        attachment_number += 1
        payload = part.get_payload(decode=True) or b''
        item = {
            'id': f'attachment-{attachment_number}',
            'name': sanitize_attachment_filename(filename or '', f'attachment-{attachment_number}'),
            'content_type': content_type,
            'size': len(payload),
            'is_inline': bool((is_inline or bool(content_id)) and not is_attachment),
            'content_id': content_id,
        }
        if include_content:
            item['content'] = payload
        attachments.append(item)

    return attachments


def normalize_email_content_id(value: Any) -> str:
    text = str(value or '').strip()
    if not text:
        return ''
    try:
        text = unquote(text)
    except Exception:
        pass
    return text.strip().strip('<>').strip().lower()


def build_attachment_cid_indexes(attachments: Optional[List[Dict[str, Any]]]):
    by_cid: Dict[str, Dict[str, Any]] = {}
    by_name: Dict[str, Dict[str, Any]] = {}
    image_attachments: List[Dict[str, Any]] = []
    for item in attachments or []:
        if not isinstance(item, dict) or not item.get('id'):
            continue
        cid = normalize_email_content_id(item.get('content_id') or item.get('contentId') or '')
        if cid and cid not in by_cid:
            by_cid[cid] = item
        name = str(item.get('name') or '').strip().lower()
        if name and name not in by_name:
            by_name[name] = item
        content_type = str(item.get('content_type') or item.get('contentType') or '').lower()
        if content_type.startswith('image/') or bool(item.get('is_inline') or item.get('isInline')):
            image_attachments.append(item)
    return by_cid, by_name, image_attachments


def resolve_cid_attachment(
    cid_value: Any,
    attachments: Optional[List[Dict[str, Any]]] = None,
    by_cid: Optional[Dict[str, Dict[str, Any]]] = None,
    by_name: Optional[Dict[str, Dict[str, Any]]] = None,
    image_attachments: Optional[List[Dict[str, Any]]] = None,
) -> Optional[Dict[str, Any]]:
    if by_cid is None or by_name is None or image_attachments is None:
        by_cid, by_name, image_attachments = build_attachment_cid_indexes(attachments)

    cid = normalize_email_content_id(cid_value)
    if not cid:
        return None
    if cid in by_cid:
        return by_cid[cid]
    if cid in by_name:
        return by_name[cid]
    local_part = cid.split('@', 1)[0].strip().lower()
    if local_part and local_part in by_name:
        return by_name[local_part]
    if len(image_attachments) == 1:
        return image_attachments[0]
    return None


_CID_IMG_SRC_RE = re.compile(r'''(?is)(\bsrc\s*=\s*(?P<quote>["']))\s*cid:(?P<cid>[^"']+)(?P=quote)''')
_CID_CSS_URL_RE = re.compile(
    r'''(?is)(url\(\s*(?P<quote>["']?))\s*cid:(?P<cid>[^"')\s]+)(?P=quote)\s*\)'''
)


def rewrite_html_cid_images(html: str, attachments: Optional[List[Dict[str, Any]]], url_for_attachment) -> str:
    """将 HTML 中的 cid: 图片引用替换为可访问的附件 URL。"""
    if not html or 'cid:' not in html.lower():
        return html

    by_cid, by_name, image_attachments = build_attachment_cid_indexes(attachments)

    def replace_match(match: re.Match) -> str:
        attachment = resolve_cid_attachment(
            match.group('cid'),
            by_cid=by_cid,
            by_name=by_name,
            image_attachments=image_attachments,
        )
        if not attachment:
            return match.group(0)
        try:
            url = url_for_attachment(attachment)
        except Exception:
            return match.group(0)
        if not url:
            return match.group(0)
        quote = match.group('quote') or ''
        prefix = match.group(1)
        if match.re is _CID_CSS_URL_RE:
            return f'{prefix}{url}{quote})'
        return f'{prefix}{url}{quote}'

    rewritten = _CID_IMG_SRC_RE.sub(replace_match, html)
    rewritten = _CID_CSS_URL_RE.sub(replace_match, rewritten)
    return rewritten


def build_email_attachment_access_url(
    email_addr: str,
    message_id: str,
    attachment: Dict[str, Any],
    method: str = 'graph',
    folder: str = 'inbox',
    id_mode: str = '',
    inline: bool = False,
) -> str:
    query_items = [
        ('method', method or 'graph'),
        ('folder', folder or 'inbox'),
    ]
    if id_mode:
        query_items.append(('id_mode', id_mode))
    if inline:
        query_items.append(('inline', '1'))
    attachment_id = str(attachment.get('id') or '')
    path = (
        f"/api/email/{quote(str(email_addr or ''), safe='')}/"
        f"{quote(str(message_id or ''), safe='')}/"
        f"attachments/{quote(attachment_id, safe='')}"
    )
    query = '&'.join(
        f"{quote(str(key), safe='')}={quote(str(value), safe='')}"
        for key, value in query_items
    )
    return f"{path}?{query}"


def prepare_email_detail_inline_images(
    email_detail: Optional[Dict[str, Any]],
    email_addr: str,
    method: str = 'graph',
    folder: str = 'inbox',
    id_mode: str = '',
) -> Dict[str, Any]:
    """返回详情副本，并将正文中的 cid: 引用改写为附件下载地址（不回写缓存）。"""
    if not isinstance(email_detail, dict):
        return {}

    prepared = dict(email_detail)
    # 这个字段属于本次后端处理，不沿用缓存/邮件元数据里可能存在的同名值。
    prepared.pop('inline_image_urls', None)
    body = str(prepared.get('body') or '')
    source_attachments = prepared.get('attachments') if isinstance(prepared.get('attachments'), list) else []
    attachments = []
    for attachment in source_attachments:
        if isinstance(attachment, dict):
            attachment_copy = dict(attachment)
            attachment_copy.pop('inline_image_url', None)
            attachments.append(attachment_copy)
        else:
            attachments.append(attachment)
    if isinstance(prepared.get('attachments'), list):
        prepared['attachments'] = attachments
    body_type = str(prepared.get('body_type') or '').lower()
    if 'cid:' not in body.lower():
        return prepared
    if body_type and body_type != 'html' and '<img' not in body.lower():
        return prepared

    message_id = str(prepared.get('id') or '')
    resolved_id_mode = str(id_mode or prepared.get('id_mode') or '').strip().lower()
    resolved_folder = str(folder or prepared.get('folder') or 'inbox')
    inline_urls_by_attachment_id: Dict[str, str] = {}

    def url_for_attachment(attachment: Dict[str, Any]) -> str:
        url = build_email_attachment_access_url(
            email_addr,
            message_id,
            attachment,
            method=method,
            folder=resolved_folder,
            id_mode=resolved_id_mode,
            inline=True,
        )
        attachment_id = str(attachment.get('id') or '')
        if attachment_id:
            inline_urls_by_attachment_id.setdefault(attachment_id, url)
        return url

    # Attachments carry the authoritative Content-ID. Prepare their exact request-context
    # URLs even when the CID appears in srcset/background/style rather than a simple img src.
    for attachment in attachments:
        if not isinstance(attachment, dict) or not attachment.get('id'):
            continue
        content_id = normalize_email_content_id(attachment.get('content_id') or attachment.get('contentId'))
        content_type = str(attachment.get('content_type') or attachment.get('contentType') or '').lower()
        if content_id or content_type.startswith('image/') or attachment.get('is_inline') or attachment.get('isInline'):
            url_for_attachment(attachment)

    prepared['body'] = rewrite_html_cid_images(body, attachments, url_for_attachment)
    if inline_urls_by_attachment_id:
        for attachment in attachments:
            if not isinstance(attachment, dict):
                continue
            url = inline_urls_by_attachment_id.get(str(attachment.get('id') or ''))
            if url:
                attachment['inline_image_url'] = url
    return prepared


def get_message_attachment_by_id(msg, attachment_id: str) -> Optional[Dict[str, Any]]:
    for attachment in extract_message_attachments(msg, include_content=True):
        if attachment.get('id') == attachment_id:
            return attachment
    return None


def get_raw_email_imap_generic(email_addr: str, imap_password: str, imap_host: str,
                               imap_port: int, message_id: str, folder: str = 'inbox',
                               provider: str = 'custom', proxy_url: str = '',
                               preferred_id_mode: str = 'uid') -> Optional[bytes]:
    """使用通用 IMAP 获取原始 MIME 邮件源码。"""
    if not message_id:
        return None

    connection = None
    try:
        connection = create_imap_connection(imap_host, imap_port, proxy_url)
        connection.login(email_addr, imap_password)
        selected_folder, _folder_diagnostics = resolve_imap_folder(connection, provider, folder, readonly=True)
        if not selected_folder:
            return None

        status, msg_data, _fetch_mode, _fetch_attempts = fetch_imap_message(
            connection,
            str(message_id),
            '(RFC822)',
            preferred_mode=preferred_id_mode or 'uid'
        )
        if status != 'OK' or not msg_data:
            return None
        raw_email, _response_text = parse_imap_fetch_response(msg_data)
        return raw_email
    except ImapMessageIdentityError:
        raise
    except Exception:
        return None
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def build_email_detail_from_message(msg, message_id: str, date_value: str = '') -> Dict[str, Any]:
    body_text, body_html = extract_text_and_html(msg)
    return attach_preferred_reply_address(
        {
            'id': str(message_id),
            'subject': decode_header_value(msg.get('Subject', '无主题')),
            'from': decode_header_value(msg.get('From', '未知发件人')),
            'to': decode_header_value(msg.get('To', '')),
            'cc': decode_header_value(msg.get('Cc', '')),
            'self_copy_header': decode_header_value(msg.get(SELF_COPY_HEADER, '')),
            'date': date_value or msg.get('Date', ''),
            'body': body_html or body_text,
            'body_type': 'html' if body_html else 'text',
            'attachments': extract_message_attachments(msg),
        },
        header_reply_to=decode_header_value(msg.get('Reply-To', '')),
    )


def has_message_attachments(msg) -> bool:
    return len(extract_message_attachments(msg)) > 0


def list_item_body_fields(msg) -> Dict[str, str]:
    body_text, body_html = extract_text_and_html(msg)
    preview_source = body_text or strip_html_content(body_html)
    preview = preview_source[:200] + ('...' if len(preview_source) > 200 else '')
    fields = {'body_preview': preview}
    if body_html:
        fields['body'] = body_html
        fields['body_type'] = 'html'
    elif body_text:
        fields['body'] = body_text
        fields['body_type'] = 'text'
    return fields


def create_imap_connection(imap_host: str, imap_port: int = 993, proxy_url: str = ''):
    host = (imap_host or '').strip()
    port = int(imap_port or 993)
    if not host:
        raise ValueError('IMAP host 不能为空')
    try:
        with proxy_socket_context(proxy_url):
            return imaplib.IMAP4_SSL(host, port, timeout=IMAP_TIMEOUT)
    except TypeError:
        old_timeout = socket.getdefaulttimeout()
        socket.setdefaulttimeout(IMAP_TIMEOUT)
        try:
            with proxy_socket_context(proxy_url):
                return imaplib.IMAP4_SSL(host, port)
        finally:
            socket.setdefaulttimeout(old_timeout)


def quote_imap_id_value(value: str) -> str:
    return str(value or '').replace('\\', '\\\\').replace('"', r'\"')


def build_imap_id_payload() -> Optional[str]:
    parts = []
    for key, value in IMAP_IDENTITY_FIELDS.items():
        if not value:
            continue
        parts.append(f'"{quote_imap_id_value(key)}"')
        parts.append(f'"{quote_imap_id_value(value)}"')
    if not parts:
        return None
    return f'({" ".join(parts)})'


def send_imap_id(mail, provider: str, imap_host: str) -> Dict[str, Any]:
    payload = build_imap_id_payload()
    if not payload:
        return {'attempted': False, 'reason': 'empty_payload'}
    if not hasattr(mail, 'xatom'):
        return {'attempted': False, 'reason': 'xatom_not_supported'}

    try:
        status, response = mail.xatom('ID', payload)
        return {
            'attempted': True,
            'status': str(status),
            'response': sanitize_error_details(str(response or ''))[:300],
            'fields': [key for key, value in IMAP_IDENTITY_FIELDS.items() if value],
            'provider': provider,
            'imap_host': imap_host,
        }
    except Exception as exc:
        return {
            'attempted': True,
            'status': type(exc).__name__,
            'response': sanitize_error_details(str(exc))[:300],
            'fields': [key for key, value in IMAP_IDENTITY_FIELDS.items() if value],
            'provider': provider,
            'imap_host': imap_host,
        }


def build_imap_select_variants(folder_name: str) -> List[str]:
    raw_name = str(folder_name or '').strip()
    if not raw_name:
        return []

    unquoted_name = raw_name[1:-1] if raw_name.startswith('"') and raw_name.endswith('"') and len(raw_name) >= 2 else raw_name
    variants = []
    for candidate in (raw_name, unquoted_name, f'"{unquoted_name}"'):
        if candidate and candidate not in variants:
            variants.append(candidate)
    return variants


def try_select_imap_folder(mail, folder_name: str, readonly: bool = True) -> tuple[Optional[str], List[Dict[str, Any]]]:
    if not folder_name:
        return None, []

    attempts = []
    readonly_modes = [readonly]
    if readonly:
        readonly_modes.append(False)

    for use_readonly in readonly_modes:
        for candidate in build_imap_select_variants(folder_name):
            try:
                status, response = mail.select(candidate, readonly=use_readonly)
                attempts.append({
                    'folder': candidate,
                    'readonly': use_readonly,
                    'status': str(status),
                    'response': sanitize_error_details(str(response or ''))[:200],
                })
                if status == 'OK':
                    return candidate, attempts
            except imaplib.IMAP4.readonly:
                attempts.append({
                    'folder': candidate,
                    'readonly': use_readonly,
                    'status': 'READONLY',
                    'response': 'mailbox selected as read-only',
                })
                return candidate, attempts
            except Exception as exc:
                attempts.append({
                    'folder': candidate,
                    'readonly': use_readonly,
                    'status': type(exc).__name__,
                    'response': sanitize_error_details(str(exc))[:200],
                })
    return None, attempts


def extract_imap_exists_count(select_response: Any) -> int:
    if isinstance(select_response, (list, tuple)):
        for item in select_response:
            if isinstance(item, (bytes, bytearray)):
                text = item.decode('utf-8', errors='ignore').strip()
            else:
                text = str(item or '').strip()
            if text.isdigit():
                try:
                    return int(text)
                except ValueError:
                    continue
    text = str(select_response or '')
    match = re.search(r"\b(\d+)\b", text)
    if match:
        try:
            return int(match.group(1))
        except ValueError:
            return 0
    return 0


def resolve_imap_folder(mail, provider: str, folder: str, readonly: bool = True,
                        mailbox: Optional[str] = None) -> tuple[Optional[str], Dict[str, Any]]:
    explicit_mailbox = str(mailbox or '').strip()
    if explicit_mailbox:
        selected, attempts = try_select_imap_folder(mail, explicit_mailbox, readonly=readonly)
        diagnostics = {
            'tried_folders': [explicit_mailbox],
            'direct_mailbox': True,
        }
        if attempts:
            diagnostics['select_attempts'] = attempts[-10:]
            if any(not item.get('readonly', True) for item in attempts):
                diagnostics['fallback_mode'] = 'select'
        if selected:
            return selected, diagnostics
        return None, diagnostics

    candidates = []
    for folder_name in get_imap_folder_candidates(provider, folder):
        if folder_name and folder_name not in candidates:
            candidates.append(folder_name)

    select_attempts = []
    for folder_name in candidates:
        selected, attempts = try_select_imap_folder(mail, folder_name, readonly=readonly)
        select_attempts.extend(attempts)
        if selected:
            diagnostics = {'tried_folders': candidates}
            if attempts and any(not item.get('readonly', True) for item in attempts):
                diagnostics['fallback_mode'] = 'select'
            if select_attempts:
                diagnostics['select_attempts'] = select_attempts[-10:]
            return selected, diagnostics

    available_folders = list_imap_mailboxes(mail)
    ranked_folders = rank_imap_listed_mailboxes(folder, candidates, available_folders)
    for folder_name in ranked_folders:
        selected, attempts = try_select_imap_folder(mail, folder_name, readonly=readonly)
        select_attempts.extend(attempts)
        if selected:
            return selected, {
                'tried_folders': candidates,
                'available_folders': available_folders[:20],
                'matched_folders': ranked_folders[:10],
                'fallback_mode': 'select' if any(not item.get('readonly', True) for item in attempts) else '',
                'select_attempts': select_attempts[-10:],
            }

    diagnostics = {'tried_folders': candidates}
    if available_folders:
        diagnostics['available_folders'] = available_folders[:20]
    if ranked_folders:
        diagnostics['matched_folders'] = ranked_folders[:10]
    if select_attempts:
        diagnostics['select_attempts'] = select_attempts[-10:]
    return None, diagnostics


def normalize_imap_auth_error(provider: str, imap_host: str, raw_message: str) -> str:
    message = sanitize_error_details(str(raw_message or '')).strip() or 'IMAP 认证失败'
    if 'unsafe login' in message.lower():
        if (provider or '').strip().lower() in {'126', '163'}:
            return '网易邮箱拦截了当前 IMAP 登录（Unsafe Login），请在网页端开启 IMAP 并使用客户端授权码；若仍失败，说明当前网络或服务器 IP 被风控'
        return '邮箱服务商拦截了当前 IMAP 登录（Unsafe Login），请检查是否已开启 IMAP 并改用授权码'
    if (provider or '').strip().lower() == 'gmail':
        return 'IMAP 认证失败，请使用 Gmail 应用专用密码并确认已开启 IMAP'
    if ((provider or '').strip().lower() == 'outlook' or (imap_host or '').strip().lower() in {IMAP_SERVER_NEW, IMAP_SERVER_OLD}) and 'basicauthblocked' in message.lower():
        return 'Outlook 已阻止 Basic Auth，请改用 Outlook OAuth 导入'
    return message


def get_imap_access_block_error(provider: str, folder: str, diagnostics: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    attempts = diagnostics.get('select_attempts') or []
    unsafe_attempts = []
    for item in attempts:
        response_text = str(item.get('response') or '')
        status_text = str(item.get('status') or '')
        if 'unsafe login' in response_text.lower() or 'unsafe login' in status_text.lower():
            unsafe_attempts.append(item)

    if not unsafe_attempts:
        return None

    provider_key = (provider or '').strip().lower()
    if provider_key in {'126', '163'}:
        message = '网易邮箱拦截了当前 IMAP 登录（Unsafe Login），请在网页端开启 IMAP 并使用客户端授权码；若仍失败，说明当前网络或服务器 IP 被网易风控'
    else:
        message = '邮箱服务商拦截了当前 IMAP 登录（Unsafe Login），请确认已开启 IMAP、使用授权码，并检查当前网络或代理是否被风控'

    return build_error_payload(
        'IMAP_UNSAFE_LOGIN_BLOCKED',
        message,
        'IMAPSecurityError',
        403,
        {
            'provider': provider,
            'folder': folder,
            **diagnostics,
        }
    )


def search_imap_message_ids(mail) -> tuple[Optional[List[bytes]], str, List[Dict[str, Any]]]:
    attempts: List[Dict[str, Any]] = []

    try:
        status, data = mail.uid('SEARCH', None, 'ALL')
        attempts.append({
            'mode': 'uid',
            'status': str(status),
            'response': sanitize_error_details(str(data or ''))[:200],
        })
        if status == 'OK':
            payload = data[0] if data else b''
            return payload.split() if payload else [], 'uid', attempts
    except Exception as exc:
        attempts.append({
            'mode': 'uid',
            'status': type(exc).__name__,
            'response': sanitize_error_details(str(exc))[:200],
        })

    try:
        status, data = mail.search(None, 'ALL')
        attempts.append({
            'mode': 'sequence',
            'status': str(status),
            'response': sanitize_error_details(str(data or ''))[:200],
        })
        if status == 'OK':
            payload = data[0] if data else b''
            return payload.split() if payload else [], 'sequence', attempts
    except Exception as exc:
        attempts.append({
            'mode': 'sequence',
            'status': type(exc).__name__,
            'response': sanitize_error_details(str(exc))[:200],
        })

    return None, '', attempts


def is_imap_search_protocol_rejection(attempts: List[Dict[str, Any]]) -> bool:
    """SEARCH 是否全部被服务器用 NO/BAD 拒绝。连接仍可用时才能按序列号枚举。"""
    if not attempts:
        return False
    return all(str(item.get('status') or '') in ('NO', 'BAD') for item in attempts)


def is_imap_search_response_too_large(attempts: List[Dict[str, Any]]) -> bool:
    """SEARCH ALL 是否超过 imaplib 单行 1MB 上限。超限后连接已失步，必须重连。"""
    for item in attempts:
        response = str(item.get('response') or '')
        if 'got more than' in response and 'bytes' in response:
            return True
    return False


def selected_imap_exists_count(folder_diagnostics: Dict[str, Any]) -> int:
    selected_exists = 0
    for attempt in reversed((folder_diagnostics or {}).get('select_attempts') or []):
        if str(attempt.get('status') or '') == 'OK':
            selected_exists = extract_imap_exists_count(attempt.get('response'))
            if selected_exists > 0:
                break
    return selected_exists


def finalize_imap_search_ids(mail, message_ids: Optional[List[bytes]], search_mode: str,
                             attempts: List[Dict[str, Any]], selected_exists: int,
                             reopen) -> tuple[Any, Optional[List[bytes]], str]:
    """SEARCH 被拒绝或响应超限时，改为按当前文件夹 EXISTS 枚举序列号。"""
    if message_ids is None:
        if selected_exists > 0 and is_imap_search_protocol_rejection(attempts):
            return mail, build_sequence_message_ids(selected_exists), 'sequence'
        if selected_exists > 0 and is_imap_search_response_too_large(attempts):
            new_mail, new_exists = reopen()
            if new_mail is not None and new_exists > 0:
                try:
                    mail.logout()
                except Exception:
                    pass
                return new_mail, build_sequence_message_ids(new_exists), 'sequence'
        return mail, None, ''
    if not message_ids and selected_exists > 0:
        return mail, build_sequence_message_ids(selected_exists), 'sequence'
    return mail, message_ids, search_mode or 'uid'


def is_gmail_imap_host(imap_host: str) -> bool:
    return str(imap_host or '').strip().lower().rstrip('.') in {'imap.gmail.com', 'imap.googlemail.com'}


def close_imap_list_connection(mail, discard: bool = False) -> None:
    """限制列表连接注销等待，避免异常网络把取信拖死。"""
    try:
        if mail is None or discard:
            return
        sock = getattr(mail, 'sock', None)
        if sock is not None:
            timeout = sock.gettimeout()
            sock.settimeout(min(timeout, 1) if timeout is not None else 1)
        mail.logout()
    except Exception:
        pass
    finally:
        if mail is not None and hasattr(mail, 'shutdown'):
            try:
                mail.shutdown()
            except Exception:
                pass


def build_sequence_message_ids(total_messages: int) -> List[bytes]:
    if total_messages <= 0:
        return []
    return [str(index).encode('utf-8') for index in range(1, total_messages + 1)]


def has_imap_fetch_payload(data: Any) -> bool:
    if not data:
        return False

    items = data if isinstance(data, (list, tuple)) else [data]
    for item in items:
        if not isinstance(item, tuple) or len(item) < 2:
            continue
        payload = item[1]
        if payload is None:
            continue
        if isinstance(payload, memoryview):
            payload = payload.tobytes()
        if isinstance(payload, (bytes, bytearray)):
            if payload:
                return True
            continue
        if str(payload):
            return True
    return False


def parse_imap_fetch_response(data: Any) -> tuple[bytes | None, str]:
    raw_email = None
    response_fragments: List[str] = []
    items = data if isinstance(data, (list, tuple)) else [data]

    for item in items:
        if item is None:
            continue

        if isinstance(item, tuple):
            tuple_items = list(item)
            if tuple_items:
                head = tuple_items[0]
                if isinstance(head, memoryview):
                    head = head.tobytes()
                if isinstance(head, (bytes, bytearray)):
                    response_fragments.append(head.decode('utf-8', errors='ignore'))
                elif head is not None:
                    response_fragments.append(str(head))

            for payload in tuple_items[1:]:
                if isinstance(payload, memoryview):
                    payload = payload.tobytes()
                if raw_email is None and isinstance(payload, (bytes, bytearray)) and payload:
                    raw_email = bytes(payload)
                    continue
                if isinstance(payload, (bytes, bytearray)):
                    response_fragments.append(payload.decode('utf-8', errors='ignore'))
                elif payload is not None:
                    response_fragments.append(str(payload))
            continue

        if isinstance(item, memoryview):
            item = item.tobytes()
        if isinstance(item, (bytes, bytearray)):
            response_fragments.append(item.decode('utf-8', errors='ignore'))
        else:
            response_fragments.append(str(item))

    return raw_email, ' '.join(fragment for fragment in response_fragments if fragment).strip()


class ImapMessageIdentityError(ValueError):
    def __init__(self, message='邮件标识已失效，请刷新邮件列表后重试', code='IMAP_MESSAGE_ID_EXPIRED'):
        super().__init__(message)
        self.code = code


def imap_identity_error_result(error: ImapMessageIdentityError) -> Dict[str, Any]:
    return {'success': False, 'error': build_error_payload(
        error.code, str(error), 'IMAPMessageIdentityError',
        {'IMAP_MESSAGE_ID_EXPIRED': 409, 'EMAIL_NOT_FOUND': 404}.get(error.code, 502), '',
    )}


def imap_attempt_error(attempts: List[Dict[str, Any]], fallback: Dict[str, Any]) -> Dict[str, Any]:
    if attempts and isinstance(attempts[0], dict) and isinstance(attempts[0].get('error'), dict):
        return attempts[0]['error']
    return fallback


def get_imap_uidvalidity(mail) -> str:
    responses = getattr(mail, 'untagged_responses', {})
    values = responses.get('UIDVALIDITY') if isinstance(responses, dict) else None
    value = values[-1] if isinstance(values, (list, tuple)) and values else values
    value = value.decode('ascii', errors='ignore') if isinstance(value, bytes) else str(value or '')
    return str(int(value)) if value.isdigit() and int(value) > 0 else ''


def encode_imap_message_id(uid: str, uidvalidity: str) -> str:
    return f'imap:{uidvalidity}:{uid}' if uidvalidity else uid


def resolve_imap_message_uid(mail, message_id: Any, id_mode: str = 'uid') -> str:
    if str(id_mode or 'uid').strip().lower() != 'uid':
        raise ImapMessageIdentityError()
    value = message_id.decode('ascii', errors='ignore') if isinstance(message_id, bytes) else str(message_id)
    match = re.fullmatch(r'imap:([1-9]\d*):([1-9]\d*)', value)
    if match:
        validity, uid = match.groups()
        if validity != get_imap_uidvalidity(mail):
            raise ImapMessageIdentityError('邮箱标识已变化，请重新同步邮件列表后重试')
        return uid
    if re.fullmatch(r'[1-9]\d*', value):
        # 只接受调用方明确标为 UID 的裸数字，不把旧序列号改标为 UID。
        return value
    raise ImapMessageIdentityError()


def imap_response_uids(data: Any) -> set[str]:
    uids = set()
    for item in data or []:
        metadata = item[0] if isinstance(item, tuple) else item
        if isinstance(metadata, bytes):
            uids.update(uid.decode('ascii') for uid in re.findall(rb'\bUID\s+([1-9]\d*)\b', metadata, re.IGNORECASE))
    return uids


def fetch_imap_message(mail, message_id: Any, query: str, preferred_mode: str = 'uid',
                       allow_id_mode_fallback: bool = True) -> tuple[str, Any, str, List[Dict[str, Any]]]:
    """只按 UID 取信。保留旧参数，但不再把同一个数字回退成序列号。"""
    del allow_id_mode_fallback
    uid = resolve_imap_message_uid(mail, message_id, preferred_mode)
    attempts: List[Dict[str, Any]] = []
    try:
        status, data = mail.uid('FETCH', uid, query)
        payload_present = has_imap_fetch_payload(data)
        attempts.append({
            'mode': 'uid',
            'status': str(status),
            'response': sanitize_error_details(str(data or ''))[:200],
            'payload_present': payload_present,
        })
        if status == 'OK':
            if not payload_present:
                raise ImapMessageIdentityError('邮件已不存在，请刷新列表后重试', 'EMAIL_NOT_FOUND')
            if imap_response_uids(data) != {uid}:
                raise ImapMessageIdentityError('无法确认返回邮件的 UID，请刷新列表后重试')
            return status, data, 'uid', attempts
    except ImapMessageIdentityError:
        raise
    except Exception as exc:
        attempts.append({
            'mode': 'uid',
            'status': type(exc).__name__,
            'response': sanitize_error_details(str(exc))[:200],
        })
    return 'NO', None, '', attempts


def store_imap_message_flags(mail, message_id: Any, action: str = '+FLAGS.SILENT',
                             flags: str = r'(\Seen)',
                             preferred_mode: str = 'uid') -> tuple[bool, str, List[Dict[str, Any]]]:
    attempts: List[Dict[str, Any]] = []
    try:
        uid = resolve_imap_message_uid(mail, message_id, preferred_mode)
        # UID STORE 对不存在的 UID 也可能返回 OK，先确认目标存在，避免随后误 EXPUNGE。
        status, data = mail.uid('FETCH', uid, '(UID)')
        if status != 'OK':
            attempts.append({
                'mode': 'uid',
                'command': 'FETCH',
                'status': str(status),
                'response': sanitize_error_details(str(data or ''))[:200],
            })
            return False, '', attempts
        if uid not in imap_response_uids(data):
            raise ImapMessageIdentityError('邮件已不存在，请刷新列表后重试', 'EMAIL_NOT_FOUND')
        status, data = mail.uid('STORE', uid, action, flags)
        attempts.append({
            'mode': 'uid',
            'status': str(status),
            'response': sanitize_error_details(str(data or ''))[:200],
        })
        if status == 'OK':
            return True, 'uid', attempts
    except ImapMessageIdentityError as exc:
        attempts.append({
            'mode': 'uid',
            'status': 'IDENTITY_EXPIRED',
            'error': imap_identity_error_result(exc)['error'],
        })
    except Exception as exc:
        attempts.append({
            'mode': 'uid',
            'status': type(exc).__name__,
            'response': sanitize_error_details(str(exc))[:200],
        })
    return False, '', attempts


IMAP_LIST_FETCH_QUERY = '(UID FLAGS INTERNALDATE RFC822)'


def fetch_listed_imap_message(mail, message_id: Any, search_mode: str) -> tuple[str, Any, List[Dict[str, Any]]]:
    """列表分页可以按序列号寻址，但返回给调用方的 ID 必须是 UID。"""
    if str(search_mode or 'uid') == 'sequence':
        message_text = message_id.decode('utf-8', errors='ignore') if isinstance(message_id, (bytes, bytearray)) else str(message_id)
        attempts: List[Dict[str, Any]] = []
        try:
            status, data = mail.fetch(message_text, IMAP_LIST_FETCH_QUERY)
        except Exception as exc:
            attempts.append({
                'mode': 'sequence',
                'status': type(exc).__name__,
                'response': sanitize_error_details(str(exc))[:200],
            })
            return 'NO', None, attempts
        payload_present = has_imap_fetch_payload(data)
        attempts.append({
            'mode': 'sequence',
            'status': str(status),
            'response': sanitize_error_details(str(data or ''))[:200],
            'payload_present': payload_present,
        })
        if status != 'OK' or not payload_present:
            return status, data, attempts
        if len(imap_response_uids(data)) != 1:
            raise ImapMessageIdentityError('服务器未返回邮件 UID，无法安全读取列表', 'IMAP_STABLE_ID_UNAVAILABLE')
        return status, data, attempts

    status, data, _mode, attempts = fetch_imap_message(
        mail, message_id, IMAP_LIST_FETCH_QUERY, preferred_mode='uid'
    )
    return status, data, attempts


def listed_imap_public_id(mail, requested_id: Any, data: Any, search_mode: str) -> str:
    uids = imap_response_uids(data)
    if str(search_mode or 'uid') == 'sequence':
        uid = next(iter(uids))
    else:
        requested = requested_id.decode('ascii', errors='ignore') if isinstance(requested_id, bytes) else str(requested_id)
        requested = requested.strip()
        if uids and requested not in uids:
            raise ImapMessageIdentityError('无法确认返回邮件的 UID，请刷新列表后重试')
        uid = requested if re.fullmatch(r'[1-9]\d*', requested) else ''
        if not uid and len(uids) == 1:
            uid = next(iter(uids))
        if not uid:
            raise ImapMessageIdentityError('服务器未返回邮件 UID，无法安全读取列表', 'IMAP_STABLE_ID_UNAVAILABLE')
    return encode_imap_message_id(uid, get_imap_uidvalidity(mail))


def mark_email_items_seen_imap(mail, items: List[Dict[str, Any]], provider: str,
                               default_mode: str = 'uid', is_read: bool = True) -> Dict[str, Any]:
    success_count = 0
    updated_ids: List[str] = []
    errors: List[Any] = []
    grouped_items: Dict[str, List[Dict[str, Any]]] = {}
    target_is_read = bool(is_read)
    action = '+FLAGS.SILENT' if target_is_read else '-FLAGS.SILENT'
    action_label = '已读' if target_is_read else '未读'

    for item in items or []:
        message_id = str(item.get('id', '') or '').strip()
        folder = str(item.get('folder', 'inbox') or 'inbox').strip().lower()
        if not message_id:
            errors.append({
                'id': '',
                'error': build_error_payload(
                    'EMAIL_MARK_READ_INVALID',
                    'message_id 不能为空',
                    'ValidationError',
                    400,
                    item
                )
            })
            continue
        grouped_items.setdefault(folder, []).append({
            'id': message_id,
            'folder': folder,
            'id_mode': str(item.get('id_mode', '') or '').strip().lower(),
        })

    for folder, folder_items in grouped_items.items():
        selected_folder, folder_diagnostics = resolve_imap_folder(mail, provider, folder, readonly=False)
        if not selected_folder:
            folder_error = build_error_payload(
                'IMAP_FOLDER_NOT_FOUND',
                'IMAP 文件夹不存在或无权访问',
                'IMAPFolderError',
                400,
                {
                    'provider': provider,
                    'folder': folder,
                    **folder_diagnostics,
                }
            )
            errors.extend({'id': item['id'], 'error': folder_error} for item in folder_items)
            continue

        for item in folder_items:
            preferred_mode = item.get('id_mode') or default_mode
            success, used_mode, attempts = store_imap_message_flags(
                mail,
                item['id'],
                action=action,
                flags=r'(\Seen)',
                preferred_mode=preferred_mode
            )
            if success:
                success_count += 1
                updated_ids.append(item['id'])
                item['id_mode'] = used_mode
                continue

            errors.append({
                'id': item['id'],
                'error': imap_attempt_error(attempts, build_error_payload(
                    'EMAIL_MARK_READ_FAILED',
                    f'标记邮件{action_label}失败',
                    'IMAPStoreError',
                    502,
                    {
                        'provider': provider,
                        'folder': selected_folder,
                        'message_id': item['id'],
                        'store_attempts': attempts[:10],
                    }
                ))
            })

    total_count = sum(len(group) for group in grouped_items.values())
    failed_count = total_count - success_count + sum(1 for item in errors if not item.get('id'))
    return {
        'success': failed_count == 0,
        'success_count': success_count,
        'failed_count': failed_count,
        'updated_ids': updated_ids,
        'is_read': target_is_read,
        'errors': errors,
    }


def mark_email_items_flagged_imap(mail, items: List[Dict[str, Any]], provider: str,
                                  flagged: bool = True, default_mode: str = 'uid') -> Dict[str, Any]:
    success_count = 0
    updated_ids: List[str] = []
    errors: List[Any] = []
    grouped_items: Dict[str, List[Dict[str, Any]]] = {}
    action = '+FLAGS.SILENT' if flagged else '-FLAGS.SILENT'

    for item in items or []:
        message_id = str(item.get('id', '') or '').strip()
        folder = str(item.get('folder', 'inbox') or 'inbox').strip().lower()
        if not message_id:
            errors.append({
                'id': '',
                'error': build_error_payload(
                    'EMAIL_MARK_FLAG_INVALID',
                    'message_id 不能为空',
                    'ValidationError',
                    400,
                    item
                )
            })
            continue
        grouped_items.setdefault(folder, []).append({
            'id': message_id,
            'folder': folder,
            'id_mode': str(item.get('id_mode', '') or '').strip().lower(),
        })

    for folder, folder_items in grouped_items.items():
        selected_folder, folder_diagnostics = resolve_imap_folder(mail, provider, folder, readonly=False)
        if not selected_folder:
            folder_error = build_error_payload(
                'IMAP_FOLDER_NOT_FOUND',
                'IMAP 文件夹不存在或无权访问',
                'IMAPFolderError',
                400,
                {
                    'provider': provider,
                    'folder': folder,
                    **folder_diagnostics,
                }
            )
            for folder_item in folder_items:
                errors.append({'id': folder_item['id'], 'error': folder_error})
            continue

        for folder_item in folder_items:
            preferred_mode = folder_item.get('id_mode') or default_mode
            success, used_mode, attempts = store_imap_message_flags(
                mail,
                folder_item['id'],
                action=action,
                flags=r'(\Flagged)',
                preferred_mode=preferred_mode if preferred_mode in {'uid', 'sequence'} else default_mode,
            )
            if success:
                success_count += 1
                updated_ids.append(folder_item['id'])
                continue
            errors.append({
                'id': folder_item['id'],
                'error': imap_attempt_error(attempts, build_error_payload(
                    'EMAIL_MARK_FLAG_FAILED',
                    '标记邮件 Flag 失败',
                    'IMAPStoreError',
                    500,
                    {
                        'folder': folder,
                        'selected_folder': selected_folder,
                        'preferred_mode': preferred_mode,
                        'used_mode': used_mode,
                        'attempts': attempts,
                    }
                ))
            })

    failed_count = len(errors)
    return {
        'success': failed_count == 0 and success_count > 0,
        'success_count': success_count,
        'failed_count': failed_count,
        'updated_ids': updated_ids,
        'flagged': bool(flagged),
        'errors': errors,
    }


def mark_emails_read_imap_batch(email_addr: str, client_id: str, refresh_token: str,
                                items: List[Dict[str, Any]], server: str = IMAP_SERVER_NEW,
                                proxy_url: str = None,
                                fallback_proxy_urls: Optional[List[str]] = None,
                                is_read: bool = True) -> Dict[str, Any]:
    access_token = get_access_token_imap(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'updated_ids': [],
            'is_read': bool(is_read),
            'errors': [build_error_payload('IMAP_TOKEN_FAILED', '获取访问令牌失败', 'IMAPError', 401, '')],
        }

    connection = None
    try:
        with proxy_socket_context(proxy_url):
            connection = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT)
        auth_string = f"user={email_addr}\1auth=Bearer {access_token}\1\1".encode('utf-8')
        connection.authenticate('XOAUTH2', lambda x: auth_string)
        return mark_email_items_seen_imap(
            connection, items, 'outlook', default_mode='sequence', is_read=is_read
        )
    except Exception as exc:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'updated_ids': [],
            'is_read': bool(is_read),
            'errors': [build_error_payload('IMAP_CONNECT_FAILED', 'IMAP 连接失败', type(exc).__name__, 502, str(exc))],
        }
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def mark_emails_read_imap_generic_result(email_addr: str, imap_password: str, imap_host: str,
                                         items: List[Dict[str, Any]], imap_port: int = 993,
                                         provider: str = 'custom', proxy_url: str = '',
                                         is_read: bool = True) -> Dict[str, Any]:
    mail = None
    try:
        mail = create_imap_connection(imap_host, imap_port, proxy_url)
        try:
            mail.login(email_addr, imap_password)
        except imaplib.IMAP4.error as exc:
            return {
                'success': False,
                'success_count': 0,
                'failed_count': len(items or []),
                'updated_ids': [],
                'is_read': bool(is_read),
                'errors': [build_error_payload(
                    'IMAP_AUTH_FAILED',
                    normalize_imap_auth_error(provider, imap_host, str(exc)),
                    'IMAPAuthError',
                    401,
                    ''
                )],
            }

        send_imap_id(mail, provider, imap_host)
        return mark_email_items_seen_imap(mail, items, provider, default_mode='uid', is_read=is_read)
    except Exception as exc:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'updated_ids': [],
            'is_read': bool(is_read),
            'errors': [build_error_payload('IMAP_CONNECT_FAILED', sanitize_error_details(str(exc)) or 'IMAP 连接失败', 'IMAPConnectError', 502, '')],
        }
    finally:
        if mail:
            try:
                mail.logout()
            except Exception:
                pass


def mark_emails_flag_imap_batch(email_addr: str, client_id: str, refresh_token: str,
                                items: List[Dict[str, Any]], flagged: bool = True,
                                server: str = IMAP_SERVER_NEW, proxy_url: str = None,
                                fallback_proxy_urls: Optional[List[str]] = None) -> Dict[str, Any]:
    access_token = get_access_token_imap(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'updated_ids': [],
            'flagged': bool(flagged),
            'errors': [build_error_payload('IMAP_TOKEN_FAILED', '获取访问令牌失败', 'IMAPError', 401, '')],
        }

    connection = None
    try:
        with proxy_socket_context(proxy_url):
            connection = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT)
        auth_string = f"user={email_addr}\1auth=Bearer {access_token}\1\1".encode('utf-8')
        connection.authenticate('XOAUTH2', lambda x: auth_string)
        return mark_email_items_flagged_imap(connection, items, 'outlook', flagged=flagged, default_mode='sequence')
    except Exception as exc:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'updated_ids': [],
            'flagged': bool(flagged),
            'errors': [build_error_payload('IMAP_CONNECT_FAILED', 'IMAP 连接失败', type(exc).__name__, 502, str(exc))],
        }
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def mark_emails_flag_imap_generic_result(email_addr: str, imap_password: str, imap_host: str,
                                         items: List[Dict[str, Any]], flagged: bool = True,
                                         imap_port: int = 993, provider: str = 'custom',
                                         proxy_url: str = '') -> Dict[str, Any]:
    mail = None
    try:
        mail = create_imap_connection(imap_host, imap_port, proxy_url)
        try:
            mail.login(email_addr, imap_password)
        except imaplib.IMAP4.error as exc:
            return {
                'success': False,
                'success_count': 0,
                'failed_count': len(items or []),
                'updated_ids': [],
                'flagged': bool(flagged),
                'errors': [build_error_payload(
                    'IMAP_AUTH_FAILED',
                    normalize_imap_auth_error(provider, imap_host, str(exc)),
                    'IMAPAuthError',
                    401,
                    ''
                )],
            }

        send_imap_id(mail, provider, imap_host)
        return mark_email_items_flagged_imap(mail, items, provider, flagged=flagged, default_mode='uid')
    except Exception as exc:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'updated_ids': [],
            'flagged': bool(flagged),
            'errors': [build_error_payload('IMAP_CONNECT_FAILED', sanitize_error_details(str(exc)) or 'IMAP 连接失败', 'IMAPConnectError', 502, '')],
        }
    finally:
        if mail:
            try:
                mail.logout()
            except Exception:
                pass


def delete_email_items_imap(mail, items: List[Dict[str, Any]], provider: str,
                            default_mode: str = 'uid') -> Dict[str, Any]:
    """通过 IMAP 永久删除邮件：标记 \\Deleted 后 EXPUNGE。"""
    success_count = 0
    deleted_ids: List[str] = []
    errors: List[Any] = []
    grouped_items: Dict[str, List[Dict[str, Any]]] = {}

    for item in items or []:
        message_id = str(item.get('id', '') or '').strip()
        folder = str(item.get('folder', 'inbox') or 'inbox').strip().lower()
        if not message_id:
            errors.append({
                'id': '',
                'error': build_error_payload(
                    'EMAIL_DELETE_INVALID',
                    'message_id 不能为空',
                    'ValidationError',
                    400,
                    item
                )
            })
            continue
        grouped_items.setdefault(folder, []).append({
            'id': message_id,
            'folder': folder,
            'id_mode': str(item.get('id_mode', '') or '').strip().lower(),
        })

    for folder, folder_items in grouped_items.items():
        selected_folder, folder_diagnostics = resolve_imap_folder(mail, provider, folder, readonly=False)
        if not selected_folder:
            folder_error = build_error_payload(
                'IMAP_FOLDER_NOT_FOUND',
                'IMAP 文件夹不存在或无权访问',
                'IMAPFolderError',
                400,
                {
                    'provider': provider,
                    'folder': folder,
                    **folder_diagnostics,
                }
            )
            errors.extend({'id': item['id'], 'error': folder_error} for item in folder_items)
            continue

        folder_deleted_ids: List[str] = []
        for item in folder_items:
            preferred_mode = item.get('id_mode') or default_mode
            success, used_mode, attempts = store_imap_message_flags(
                mail,
                item['id'],
                action='+FLAGS.SILENT',
                flags=r'(\Deleted)',
                preferred_mode=preferred_mode,
            )
            if success:
                folder_deleted_ids.append(item['id'])
                item['id_mode'] = used_mode
                continue

            errors.append({
                'id': item['id'],
                'error': imap_attempt_error(attempts, build_error_payload(
                    'EMAIL_DELETE_FAILED',
                    '删除邮件失败',
                    'IMAPStoreError',
                    502,
                    {
                        'provider': provider,
                        'folder': selected_folder,
                        'message_id': item['id'],
                        'store_attempts': attempts[:10],
                    }
                ))
            })

        if not folder_deleted_ids:
            continue

        try:
            expunge_status, expunge_data = mail.expunge()
            if expunge_status != 'OK':
                raise imaplib.IMAP4.error(str(expunge_data or expunge_status))
            success_count += len(folder_deleted_ids)
            deleted_ids.extend(folder_deleted_ids)
        except Exception as exc:
            expunge_error = build_error_payload(
                'EMAIL_DELETE_EXPUNGE_FAILED',
                '邮件已标记删除，但永久清除失败',
                type(exc).__name__,
                502,
                {
                    'provider': provider,
                    'folder': selected_folder,
                    'message_ids': folder_deleted_ids[:20],
                    'details': sanitize_error_details(str(exc))[:200],
                }
            )
            errors.extend({'id': message_id, 'error': expunge_error} for message_id in folder_deleted_ids)

    total_count = sum(len(group) for group in grouped_items.values())
    failed_count = total_count - success_count + sum(1 for item in errors if not item.get('id'))
    return {
        'success': failed_count == 0,
        'success_count': success_count,
        'failed_count': failed_count,
        'deleted_ids': deleted_ids,
        'updated_ids': deleted_ids,
        'errors': errors,
    }


def move_imap_message_to_mailbox(mail, message_id: Any, destination_mailbox: str,
                                 preferred_mode: str = 'uid', *,
                                 safe_move: bool = False) -> tuple[bool, str, List[Dict[str, Any]]]:
    """将单封邮件移到目标邮箱；safe_move 模式只使用并验证 UID MOVE。"""
    destination = str(destination_mailbox or '').strip()
    attempts: List[Dict[str, Any]] = []
    if not destination:
        return False, '', [{'mode': preferred_mode, 'status': 'INVALID', 'response': 'empty message or destination'}]
    try:
        uid = resolve_imap_message_uid(mail, message_id, preferred_mode)
    except ImapMessageIdentityError as exc:
        attempts.append({
            'mode': str(preferred_mode or 'uid'),
            'status': 'IDENTITY_EXPIRED',
            'error': imap_identity_error_result(exc)['error'],
        })
        return False, '', attempts

    if safe_move:
        source_exists = imap_uid_exists(mail, uid)
        if source_exists is not True:
            attempts.append({
                'mode': 'uid',
                'action': 'VERIFY_SOURCE',
                'status': 'NOT_FOUND' if source_exists is False else 'UNVERIFIED',
                'response': '源 UID 不存在或无法确认，未执行移动',
            })
            return False, '', attempts

        clear_imap_copyuid_response(mail)

    status, data = '', None
    try:
        status, data = mail.uid('MOVE', uid, destination)
        attempts.append({
            'mode': 'uid',
            'action': 'MOVE',
            'status': str(status),
            'response': sanitize_error_details(str(data or ''))[:200],
        })
        if status == 'OK' and not safe_move:
            return True, 'uid', attempts
    except Exception as exc:
        attempts.append({
            'mode': 'uid',
            'action': 'MOVE',
            'status': type(exc).__name__,
            'response': sanitize_error_details(str(exc))[:200],
        })

    if safe_move:
        if attempts[-1].get('action') != 'MOVE' or status != 'OK':
            return False, '', attempts
        copyuid = parse_imap_copyuid_response(mail, data)
        if copyuid is not None:
            target_uidvalidity, source_uids, target_uids = copyuid
            if not target_uidvalidity or source_uids != {uid} or len(target_uids) != 1:
                attempts.append({
                    'mode': 'uid',
                    'action': 'VERIFY_COPYUID',
                    'status': 'INVALID',
                    'response': 'COPYUID 未与本次源 UID 一一对应',
                })
                return False, '', attempts
            target_uid = next(iter(target_uids))
            attempts.append({
                'mode': 'uid',
                'action': 'VERIFY_COPYUID',
                'status': 'OK',
                'moved_id': encode_imap_message_id(target_uid, target_uidvalidity),
            })
            return True, 'uid', attempts

        if imap_uid_exists(mail, uid) is False:
            # Some servers omit COPYUID. A vanished source UID is the strongest
            # available confirmation, but no destination UID can be returned.
            return True, 'uid', attempts
        attempts.append({
            'mode': 'uid',
            'action': 'VERIFY_MOVE',
            'status': 'UNCONFIRMED',
            'response': '服务器未返回有效 COPYUID，且无法确认源邮件已移出',
        })
        return False, '', attempts

    if attempts[-1].get('action') == 'MOVE' and status == 'OK':
        return True, 'uid', attempts

    try:
        copy_status, copy_data = mail.uid('COPY', uid, destination)
        attempts.append({
            'mode': 'uid',
            'action': 'COPY',
            'status': str(copy_status),
            'response': sanitize_error_details(str(copy_data or ''))[:200],
        })
        if copy_status == 'OK':
            store_ok, used_mode, store_attempts = store_imap_message_flags(
                mail,
                uid,
                action='+FLAGS.SILENT',
                flags=r'(\Deleted)',
                preferred_mode='uid',
            )
            attempts.extend({**item, 'action': 'STORE_DELETED'} for item in store_attempts)
            if store_ok:
                expunge_status, expunge_data = mail.expunge()
                attempts.append({
                    'mode': used_mode or 'uid',
                    'action': 'EXPUNGE',
                    'status': str(expunge_status),
                    'response': sanitize_error_details(str(expunge_data or ''))[:200],
                })
                if expunge_status == 'OK':
                    return True, used_mode or 'uid', attempts
    except Exception as exc:
        attempts.append({
            'mode': 'uid',
            'action': 'COPY_DELETE',
            'status': type(exc).__name__,
            'response': sanitize_error_details(str(exc))[:200],
        })

    return False, '', attempts


def imap_uid_exists(mail, uid: str) -> Optional[bool]:
    """验证当前选中文件夹中的 UID，None 表示服务器响应无法判定。"""
    try:
        status, data = mail.uid('FETCH', uid, '(UID)')
    except Exception:
        return None
    if status != 'OK':
        return None
    response_uids = imap_response_uids(data)
    if response_uids == {uid}:
        return True
    if not response_uids and not has_imap_fetch_payload(data):
        return False
    return None


def imap_copyuid_response_text(value: Any) -> str:
    """转换 imaplib 的 bytes 或 response tuple 为可解析文本。"""
    if isinstance(value, memoryview):
        value = value.tobytes()
    if isinstance(value, (bytes, bytearray)):
        return value.decode('utf-8', errors='ignore')
    if isinstance(value, (list, tuple)):
        return ' '.join(imap_copyuid_response_text(item) for item in value)
    return str(value or '')


def parse_single_imap_uid_set(value: str) -> Optional[str]:
    """仅接受恰好含一个 UID 的 COPYUID UID 集合。"""
    parts = str(value or '').split(',')
    if len(parts) != 1:
        return None
    endpoints = parts[0].split(':')
    if len(endpoints) == 1:
        uid = endpoints[0]
        return uid if re.fullmatch(r'[1-9]\d*', uid) else None
    if (
        len(endpoints) == 2
        and endpoints[0] == endpoints[1]
        and re.fullmatch(r'[1-9]\d*', endpoints[0])
    ):
        return endpoints[0]
    return None


def clear_imap_copyuid_response(mail) -> None:
    """丢弃上一条命令遗留的 COPYUID，避免把旧目标 UID 用到新移动上。"""
    responses = getattr(mail, 'untagged_responses', {})
    if isinstance(responses, dict):
        responses.pop('COPYUID', None)
        responses.pop(b'COPYUID', None)
    response = getattr(mail, 'response', None)
    if callable(response):
        try:
            response('COPYUID')
        except Exception:
            pass


def parse_imap_copyuid_response(mail, data: Any) -> Optional[tuple[str, set[str], set[str]]]:
    """解析 UID MOVE 返回的 COPYUID，返回目标 UIDVALIDITY、源 UID 集和目标 UID 集。"""
    pattern = re.compile(r'\bCOPYUID\s+([1-9]\d*)\s+([0-9:,]+)\s+([0-9:,]+)', re.IGNORECASE)
    data_text = imap_copyuid_response_text(data)
    matches = pattern.findall(data_text)
    if not matches:
        response = getattr(mail, 'response', None)
        if callable(response):
            try:
                response_value = response('COPYUID')
                response_text = imap_copyuid_response_text(response_value)
                matches = pattern.findall(response_text)
            except Exception:
                pass
    matches = list(dict.fromkeys(matches))
    if not matches:
        if 'COPYUID' in data_text.upper():
            return '', set(), set()
        return None
    if len(matches) != 1:
        return '', set(), set()

    uidvalidity, source_set, target_set = matches[0]
    source_uid = parse_single_imap_uid_set(source_set)
    target_uid = parse_single_imap_uid_set(target_set)
    if not source_uid or not target_uid:
        return uidvalidity, set(), set()
    return uidvalidity, {source_uid}, {target_uid}


def move_email_items_imap(mail, items: List[Dict[str, Any]], provider: str,
                          target_folder: str = 'inbox',
                          default_mode: str = 'uid', *,
                          safe_move: bool = False) -> Dict[str, Any]:
    """通过 IMAP 将邮件批量移动到目标文件夹。"""
    moved_ids: List[str] = []
    moved_id_map: Dict[str, str] = {}
    errors: List[Any] = []
    grouped_items: Dict[str, List[Dict[str, Any]]] = {}
    destination_folder = str(target_folder or 'inbox').strip().lower() or 'inbox'

    for item in items or []:
        message_id = str(item.get('id', '') or '').strip()
        folder = str(item.get('folder', 'junkemail') or 'junkemail').strip().lower()
        if not message_id:
            errors.append({
                'id': '',
                'error': build_error_payload(
                    'EMAIL_MOVE_INVALID',
                    'message_id 不能为空',
                    'ValidationError',
                    400,
                    item
                )
            })
            continue
        if folder == destination_folder:
            moved_ids.append(message_id)
            continue
        grouped_items.setdefault(folder, []).append({
            'id': message_id,
            'folder': folder,
            'id_mode': str(item.get('id_mode', '') or '').strip().lower(),
        })

    destination_mailbox, destination_diagnostics = resolve_imap_folder(
        mail, provider, destination_folder, readonly=True
    )
    if not destination_mailbox and grouped_items:
        folder_error = build_error_payload(
            'IMAP_FOLDER_NOT_FOUND',
            '目标 IMAP 文件夹不存在或无权访问',
            'IMAPFolderError',
            400,
            {
                'provider': provider,
                'folder': destination_folder,
                **destination_diagnostics,
            }
        )
        for folder_items in grouped_items.values():
            errors.extend({'id': item['id'], 'error': folder_error} for item in folder_items)
        unique_moved = list(dict.fromkeys(moved_ids))
        failed_count = sum(len(group) for group in grouped_items.values())
        return {
            'success': failed_count == 0,
            'success_count': len(unique_moved),
            'failed_count': failed_count,
            'moved_ids': unique_moved,
            'updated_ids': unique_moved,
            'deleted_ids': unique_moved,
            'errors': errors,
            **({'moved_id_map': {}} if safe_move else {}),
        }

    for folder, folder_items in grouped_items.items():
        selected_folder, folder_diagnostics = resolve_imap_folder(mail, provider, folder, readonly=False)
        if not selected_folder:
            folder_error = build_error_payload(
                'IMAP_FOLDER_NOT_FOUND',
                '源 IMAP 文件夹不存在或无权访问',
                'IMAPFolderError',
                400,
                {
                    'provider': provider,
                    'folder': folder,
                    **folder_diagnostics,
                }
            )
            errors.extend({'id': item['id'], 'error': folder_error} for item in folder_items)
            continue

        for item in folder_items:
            preferred_mode = item.get('id_mode') or default_mode
            success, used_mode, attempts = move_imap_message_to_mailbox(
                mail,
                item['id'],
                destination_mailbox,
                preferred_mode=preferred_mode,
                safe_move=safe_move,
            )
            if success:
                moved_ids.append(item['id'])
                item['id_mode'] = used_mode
                moved_id = next((
                    attempt.get('moved_id')
                    for attempt in reversed(attempts)
                    if isinstance(attempt, dict) and attempt.get('moved_id')
                ), '')
                if moved_id:
                    moved_id_map[item['id']] = moved_id
                continue

            errors.append({
                'id': item['id'],
                'error': imap_attempt_error(attempts, build_error_payload(
                    'EMAIL_MOVE_FAILED',
                    '移动邮件失败',
                    'IMAPMoveError',
                    502,
                    {
                        'provider': provider,
                        'folder': selected_folder,
                        'destination': destination_mailbox,
                        'message_id': item['id'],
                        'move_attempts': attempts[:12],
                    }
                ))
            })

    unique_moved = list(dict.fromkeys(moved_ids))
    failed_count = len([item for item in errors if item.get('id')]) + sum(
        1 for item in errors if not item.get('id')
    )
    result = {
        'success': failed_count == 0,
        'success_count': len(unique_moved),
        'failed_count': failed_count,
        'moved_ids': unique_moved,
        'updated_ids': unique_moved,
        'deleted_ids': unique_moved,
        'errors': errors,
    }
    if safe_move:
        result['moved_id_map'] = moved_id_map
    return result


def move_emails_imap_batch(email_addr: str, client_id: str, refresh_token: str,
                           items: List[Dict[str, Any]], server: str = IMAP_SERVER_NEW,
                           proxy_url: str = None,
                           fallback_proxy_urls: Optional[List[str]] = None,
                           target_folder: str = 'inbox', *,
                           safe_move: bool = False) -> Dict[str, Any]:
    access_token = get_access_token_imap(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'moved_ids': [],
            'updated_ids': [],
            'deleted_ids': [],
            'errors': [build_error_payload('IMAP_TOKEN_FAILED', '获取访问令牌失败', 'IMAPError', 401, '')],
        }

    connection = None
    try:
        with proxy_socket_context(proxy_url):
            connection = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT)
        auth_string = f"user={email_addr}\1auth=Bearer {access_token}\1\1".encode('utf-8')
        connection.authenticate('XOAUTH2', lambda x: auth_string)
        return move_email_items_imap(
            connection, items, 'outlook', target_folder=target_folder, default_mode='sequence',
            safe_move=safe_move,
        )
    except Exception as exc:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'moved_ids': [],
            'updated_ids': [],
            'deleted_ids': [],
            'errors': [build_error_payload('IMAP_CONNECT_FAILED', 'IMAP 连接失败', type(exc).__name__, 502, str(exc))],
        }
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def move_emails_imap_generic_result(email_addr: str, imap_password: str, imap_host: str,
                                    items: List[Dict[str, Any]], imap_port: int = 993,
                                    provider: str = 'custom', proxy_url: str = '',
                                    target_folder: str = 'inbox', *,
                                    safe_move: bool = False) -> Dict[str, Any]:
    mail = None
    try:
        mail = create_imap_connection(imap_host, imap_port, proxy_url)
        try:
            mail.login(email_addr, imap_password)
        except imaplib.IMAP4.error as exc:
            return {
                'success': False,
                'success_count': 0,
                'failed_count': len(items or []),
                'moved_ids': [],
                'updated_ids': [],
                'deleted_ids': [],
                'errors': [build_error_payload(
                    'IMAP_AUTH_FAILED',
                    normalize_imap_auth_error(provider, imap_host, str(exc)),
                    'IMAPAuthError',
                    401,
                    ''
                )],
            }

        send_imap_id(mail, provider, imap_host)
        return move_email_items_imap(
            mail, items, provider, target_folder=target_folder, default_mode='uid',
            safe_move=safe_move,
        )
    except Exception as exc:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'moved_ids': [],
            'updated_ids': [],
            'deleted_ids': [],
            'errors': [build_error_payload('IMAP_CONNECT_FAILED', sanitize_error_details(str(exc)) or 'IMAP 连接失败', 'IMAPConnectError', 502, '')],
        }
    finally:
        if mail:
            try:
                mail.logout()
            except Exception:
                pass


def delete_emails_imap_batch(email_addr: str, client_id: str, refresh_token: str,
                             items: List[Dict[str, Any]], server: str = IMAP_SERVER_NEW,
                             proxy_url: str = None,
                             fallback_proxy_urls: Optional[List[str]] = None) -> Dict[str, Any]:
    access_token = get_access_token_imap(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'deleted_ids': [],
            'updated_ids': [],
            'errors': [build_error_payload('IMAP_TOKEN_FAILED', '获取访问令牌失败', 'IMAPError', 401, '')],
        }

    connection = None
    try:
        with proxy_socket_context(proxy_url):
            connection = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT)
        auth_string = f"user={email_addr}\1auth=Bearer {access_token}\1\1".encode('utf-8')
        connection.authenticate('XOAUTH2', lambda x: auth_string)
        return delete_email_items_imap(connection, items, 'outlook', default_mode='sequence')
    except Exception as exc:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'deleted_ids': [],
            'updated_ids': [],
            'errors': [build_error_payload('IMAP_CONNECT_FAILED', 'IMAP 连接失败', type(exc).__name__, 502, str(exc))],
        }
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def delete_emails_imap_generic_result(email_addr: str, imap_password: str, imap_host: str,
                                      items: List[Dict[str, Any]], imap_port: int = 993,
                                      provider: str = 'custom', proxy_url: str = '') -> Dict[str, Any]:
    mail = None
    try:
        mail = create_imap_connection(imap_host, imap_port, proxy_url)
        try:
            mail.login(email_addr, imap_password)
        except imaplib.IMAP4.error as exc:
            return {
                'success': False,
                'success_count': 0,
                'failed_count': len(items or []),
                'deleted_ids': [],
                'updated_ids': [],
                'errors': [build_error_payload(
                    'IMAP_AUTH_FAILED',
                    normalize_imap_auth_error(provider, imap_host, str(exc)),
                    'IMAPAuthError',
                    401,
                    ''
                )],
            }

        send_imap_id(mail, provider, imap_host)
        return delete_email_items_imap(mail, items, provider, default_mode='uid')
    except Exception as exc:
        return {
            'success': False,
            'success_count': 0,
            'failed_count': len(items or []),
            'deleted_ids': [],
            'updated_ids': [],
            'errors': [build_error_payload('IMAP_CONNECT_FAILED', sanitize_error_details(str(exc)) or 'IMAP 连接失败', 'IMAPConnectError', 502, '')],
        }
    finally:
        if mail:
            try:
                mail.logout()
            except Exception:
                pass


def get_emails_imap_generic(email_addr: str, imap_password: str, imap_host: str,
                            imap_port: int = 993, folder: str = 'inbox',
                            provider: str = 'custom', skip: int = 0, top: int = 20,
                            proxy_url: str = '',
                            mailbox: Optional[str] = None) -> Dict[str, Any]:
    mail = None
    imap_id_info = {}
    gmail_host = is_gmail_imap_host(imap_host)
    try:
        skip = max(0, int(skip or 0))
        top = max(1, int(top or 20))
        for attempt in range(2 if gmail_host else 1):
            mail = create_imap_connection(imap_host, imap_port, proxy_url)
            login_socket = getattr(mail, 'sock', None) if gmail_host else None
            login_timeout = None
            if login_socket is not None:
                login_timeout = login_socket.gettimeout()
                login_socket.settimeout(min(login_timeout, 15) if login_timeout is not None else 15)
            try:
                mail.login(email_addr, imap_password)
            except (TimeoutError, imaplib.IMAP4.abort) as exc:
                close_imap_list_connection(mail, discard=True)
                mail = None
                if not gmail_host or attempt > 0:
                    raise
                app.logger.warning('[imap] gmail login retry error_type=%s account=%s', type(exc).__name__, email_addr)
                continue
            except imaplib.IMAP4.error as exc:
                return {
                    'success': False,
                    'error': build_error_payload(
                        'IMAP_AUTH_FAILED',
                        normalize_imap_auth_error(provider, imap_host, str(exc)),
                        'IMAPAuthError',
                        401,
                        ''
                    ),
                    'error_code': 'IMAP_AUTH_FAILED'
                }
            if login_socket is not None:
                login_socket.settimeout(login_timeout)
            break

        if not gmail_host:
            imap_id_info = send_imap_id(mail, provider, imap_host)
        selected, folder_diagnostics = resolve_imap_folder(
            mail, provider, folder, readonly=True, mailbox=mailbox
        )
        if not selected:
            if imap_id_info:
                folder_diagnostics = {**folder_diagnostics, 'imap_id': imap_id_info}
            blocked_error = get_imap_access_block_error(provider, folder, folder_diagnostics)
            if blocked_error:
                return {
                    'success': False,
                    'error': blocked_error,
                    'error_code': 'IMAP_UNSAFE_LOGIN_BLOCKED'
                }
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_FOLDER_NOT_FOUND',
                    'IMAP 文件夹不存在或无权访问',
                    'IMAPFolderError',
                    400,
                    {
                        'provider': provider,
                        'folder': folder,
                        **folder_diagnostics,
                    }
                ),
                'error_code': 'IMAP_FOLDER_NOT_FOUND'
            }

        selected_exists = selected_imap_exists_count(folder_diagnostics)
        message_ids, search_mode, search_attempts = search_imap_message_ids(mail)

        def reopen_generic_session():
            reopened = None
            try:
                reopened = create_imap_connection(imap_host, imap_port, proxy_url)
                reopened.login(email_addr, imap_password)
                if not gmail_host:
                    send_imap_id(reopened, provider, imap_host)
                selected_name, reopened_diagnostics = resolve_imap_folder(
                    reopened, provider, folder, readonly=True, mailbox=mailbox
                )
                if not selected_name:
                    raise RuntimeError('select failed')
                return reopened, selected_imap_exists_count(reopened_diagnostics)
            except Exception:
                if reopened is not None:
                    close_imap_list_connection(reopened, discard=True)
                return None, 0

        mail, message_ids, search_mode = finalize_imap_search_ids(
            mail, message_ids, search_mode, search_attempts, selected_exists, reopen_generic_session
        )
        if message_ids is None:
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_SEARCH_FAILED',
                    'IMAP 搜索邮件失败',
                    'IMAPSearchError',
                    502,
                    {'attempts': search_attempts[:10]}
                ),
                'error_code': 'IMAP_SEARCH_FAILED'
            }

        if not message_ids:
            return {'success': True, 'emails': [], 'method': 'IMAP (Generic)', 'has_more': False}

        total = len(message_ids)
        start_idx = max(0, total - skip - top)
        end_idx = total - skip
        if start_idx >= end_idx:
            return {'success': True, 'emails': [], 'method': 'IMAP (Generic)', 'has_more': False}

        paged_uids = message_ids[start_idx:end_idx][::-1]
        emails_data = []
        for uid in paged_uids:
            try:
                f_status, f_data, _fetch_attempts = fetch_listed_imap_message(
                    mail, uid, search_mode or 'uid'
                )
                if f_status != 'OK' or not f_data:
                    continue
                raw_email, fetch_response_text = parse_imap_fetch_response(f_data)
                if not raw_email:
                    continue
                internal_date = extract_imap_internaldate(fetch_response_text)

                msg = email.message_from_bytes(raw_email)
                emails_data.append({
                    'id': listed_imap_public_id(mail, uid, f_data, search_mode or 'uid'),
                    'subject': decode_header_value(msg.get('Subject', '无主题')),
                    'from': decode_header_value(msg.get('From', '未知')),
                    'to': decode_header_value(msg.get('To', '')),
                    'cc': decode_header_value(msg.get('Cc', '')),
                    'self_copy_header': decode_header_value(msg.get(SELF_COPY_HEADER, '')),
                    'date': internal_date or msg.get('Date', ''),
                    'id_mode': 'uid',
                    'internet_message_id': normalize_internet_message_id(msg.get('Message-ID')),
                    'is_read': bool(re.search(r'\\Seen\b', fetch_response_text, flags=re.IGNORECASE)),
                    'is_flagged': bool(re.search(r'\\Flagged\b', fetch_response_text, flags=re.IGNORECASE)),
                    'has_attachments': has_message_attachments(msg),
                    **list_item_body_fields(msg),
                })
            except ImapMessageIdentityError:
                raise
            except Exception:
                continue

        emails_data.sort(key=lambda item: parse_email_datetime(item.get('date')) or datetime.min, reverse=True)
        return {
            'success': True,
            'emails': emails_data,
            'method': 'IMAP (Generic)',
            'has_more': start_idx > 0
        }
    except ImapMessageIdentityError as exc:
        return imap_identity_error_result(exc)
    except Exception as exc:
        return {
            'success': False,
            'error': build_mail_fetch_error(
                exc,
                proxy_url,
                '获取邮件',
                legacy_code='IMAP_CONNECT_FAILED',
                legacy_message=sanitize_error_details(str(exc)) or 'IMAP 连接失败',
                legacy_type='IMAPConnectError',
                legacy_status=502,
            ),
            'error_code': 'IMAP_CONNECT_FAILED'
        }
    finally:
        close_imap_list_connection(mail)


def get_email_detail_imap_generic_result(email_addr: str, imap_password: str, imap_host: str,
                                         imap_port: int = 993, message_id: str = '',
                                         folder: str = 'inbox', provider: str = 'custom',
                                         proxy_url: str = '',
                                         preferred_id_mode: str = 'uid') -> Dict[str, Any]:
    if not message_id:
        return {'success': False, 'error': build_error_payload('EMAIL_DETAIL_INVALID', 'message_id 不能为空', 'ValidationError', 400, '')}

    mail = None
    imap_id_info = {}
    try:
        mail = create_imap_connection(imap_host, imap_port, proxy_url)
        try:
            mail.login(email_addr, imap_password)
        except imaplib.IMAP4.error as exc:
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_AUTH_FAILED',
                    normalize_imap_auth_error(provider, imap_host, str(exc)),
                    'IMAPAuthError',
                    401,
                    ''
                )
            }

        imap_id_info = send_imap_id(mail, provider, imap_host)
        selected, folder_diagnostics = resolve_imap_folder(mail, provider, folder, readonly=True)
        if not selected:
            if imap_id_info:
                folder_diagnostics = {**folder_diagnostics, 'imap_id': imap_id_info}
            blocked_error = get_imap_access_block_error(provider, folder, folder_diagnostics)
            if blocked_error:
                return {
                    'success': False,
                    'error': blocked_error
                }
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_FOLDER_NOT_FOUND',
                    'IMAP 文件夹不存在或无权访问',
                    'IMAPFolderError',
                    400,
                    {
                        'provider': provider,
                        'folder': folder,
                        **folder_diagnostics,
                    }
                )
            }

        status, msg_data, _fetch_mode, _fetch_attempts = fetch_imap_message(
            mail, str(message_id), '(RFC822)', preferred_mode=preferred_id_mode or 'uid'
        )
        if status != 'OK' or not msg_data:
            return {
                'success': False,
                'error': build_error_payload(
                    'EMAIL_DETAIL_FETCH_FAILED',
                    '获取邮件详情失败',
                    'IMAPFetchError',
                    502,
                    {
                        'status': status,
                        'provider': provider,
                        'folder': selected,
                        'message_id': str(message_id),
                        'fetch_attempts': _fetch_attempts[:10],
                    }
                )
            }

        raw_email = None
        for item in msg_data:
            if isinstance(item, tuple) and len(item) >= 2:
                raw_email = item[1]
                break
        if not raw_email:
            return {
                'success': False,
                'error': build_error_payload(
                    'EMAIL_DETAIL_FETCH_FAILED',
                    '获取邮件详情失败',
                    'IMAPFetchError',
                    502,
                    {
                        'provider': provider,
                        'folder': selected,
                        'message_id': str(message_id),
                        'fetch_attempts': _fetch_attempts[:10],
                    }
                )
            }

        msg = email.message_from_bytes(raw_email)
        return {
            'success': True,
            'email': build_email_detail_from_message(msg, str(message_id))
        }
    except ImapMessageIdentityError as exc:
        return imap_identity_error_result(exc)
    except Exception as exc:
        return {'success': False, 'error': build_error_payload('IMAP_CONNECT_FAILED', sanitize_error_details(str(exc)) or 'IMAP 连接失败', 'IMAPConnectError', 502, '')}
    finally:
        if mail:
            try:
                mail.logout()
            except Exception:
                pass


def download_email_attachment_imap_result(account: str, client_id: str, refresh_token: str, message_id: str,
                                          attachment_id: str, folder: str = 'inbox', proxy_url: str = None,
                                          fallback_proxy_urls: Optional[List[str]] = None,
                                          preferred_id_mode: str = 'uid') -> Dict[str, Any]:
    """使用 Outlook IMAP 下载邮件附件"""
    access_token = get_access_token_imap(client_id, refresh_token, proxy_url, fallback_proxy_urls)
    if not access_token:
        return {
            'success': False,
            'error': build_error_payload(
                'IMAP_TOKEN_FAILED',
                '获取访问令牌失败',
                'IMAPError',
                401,
                ''
            )
        }

    connection = None
    try:
        with proxy_socket_context(proxy_url):
            connection = imaplib.IMAP4_SSL(IMAP_SERVER_NEW, IMAP_PORT, timeout=IMAP_TIMEOUT)
        auth_string = f"user={account}\1auth=Bearer {access_token}\1\1".encode('utf-8')
        connection.authenticate('XOAUTH2', lambda x: auth_string)

        selected_folder, _ = resolve_imap_folder(connection, 'outlook', folder, readonly=True)
        if not selected_folder:
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_FOLDER_NOT_FOUND',
                    'IMAP 文件夹不存在或无权访问',
                    'IMAPFolderError',
                    400,
                    {'folder': folder}
                )
            }

        preferred_mode = str(preferred_id_mode or 'uid').strip().lower()
        if preferred_mode not in {'uid', 'sequence'}:
            preferred_mode = 'uid'
        status, msg_data, _fetch_mode, fetch_attempts = fetch_imap_message(
            connection,
            message_id,
            '(RFC822)',
            preferred_mode=preferred_mode,
        )
        if status != 'OK' or not msg_data:
            return {
                'success': False,
                'error': build_error_payload(
                    'ATTACHMENT_FETCH_FAILED',
                    '获取附件失败',
                    'IMAPFetchError',
                    502,
                    {'message_id': str(message_id), 'fetch_attempts': fetch_attempts[:10]}
                )
            }

        raw_email, _fetch_response_text = parse_imap_fetch_response(msg_data)
        if not raw_email:
            return {
                'success': False,
                'error': build_error_payload(
                    'ATTACHMENT_FETCH_FAILED',
                    '获取附件失败',
                    'IMAPFetchError',
                    502,
                    {'message_id': str(message_id), 'fetch_attempts': fetch_attempts[:10]}
                )
            }
        msg = email.message_from_bytes(raw_email)
        attachment = get_message_attachment_by_id(msg, attachment_id)
        if not attachment:
            return {
                'success': False,
                'error': build_error_payload(
                    'ATTACHMENT_NOT_FOUND',
                    '附件不存在',
                    'NotFoundError',
                    404,
                    {'attachment_id': attachment_id}
                )
            }

        return {
            'success': True,
            'filename': attachment.get('name', 'attachment'),
            'content_type': attachment.get('content_type', 'application/octet-stream'),
            'content': attachment.get('content', b''),
        }
    except ImapMessageIdentityError as exc:
        return imap_identity_error_result(exc)
    except Exception as exc:
        return {
            'success': False,
            'error': build_error_payload(
                'ATTACHMENT_FETCH_FAILED',
                '获取附件失败',
                type(exc).__name__,
                500,
                str(exc)
            )
        }
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def download_email_attachment_imap_generic_result(email_addr: str, imap_password: str, imap_host: str,
                                                  imap_port: int = 993, message_id: str = '',
                                                  attachment_id: str = '', folder: str = 'inbox',
                                                  provider: str = 'custom', proxy_url: str = '',
                                                  preferred_id_mode: str = 'uid') -> Dict[str, Any]:
    """使用通用 IMAP 下载邮件附件"""
    if not message_id or not attachment_id:
        return {'success': False, 'error': build_error_payload('ATTACHMENT_INVALID', '附件参数不完整', 'ValidationError', 400, '')}

    mail = None
    try:
        mail = create_imap_connection(imap_host, imap_port, proxy_url)
        try:
            mail.login(email_addr, imap_password)
        except imaplib.IMAP4.error as exc:
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_AUTH_FAILED',
                    normalize_imap_auth_error(provider, imap_host, str(exc)),
                    'IMAPAuthError',
                    401,
                    ''
                )
            }

        send_imap_id(mail, provider, imap_host)
        selected, folder_diagnostics = resolve_imap_folder(mail, provider, folder, readonly=True)
        if not selected:
            blocked_error = get_imap_access_block_error(provider, folder, folder_diagnostics)
            if blocked_error:
                return {
                    'success': False,
                    'error': blocked_error
                }
            return {
                'success': False,
                'error': build_error_payload(
                    'IMAP_FOLDER_NOT_FOUND',
                    'IMAP 文件夹不存在或无权访问',
                    'IMAPFolderError',
                    400,
                    {
                        'provider': provider,
                        'folder': folder,
                        **folder_diagnostics,
                    }
                )
            }

        status, msg_data, _fetch_mode, fetch_attempts = fetch_imap_message(
            mail, str(message_id), '(RFC822)', preferred_mode=preferred_id_mode or 'uid'
        )
        if status != 'OK' or not msg_data:
            return {
                'success': False,
                'error': build_error_payload(
                    'ATTACHMENT_FETCH_FAILED',
                    '获取附件失败',
                    'IMAPFetchError',
                    502,
                    {
                        'provider': provider,
                        'folder': selected,
                        'message_id': str(message_id),
                        'fetch_attempts': fetch_attempts[:10],
                    }
                )
            }

        raw_email = None
        for item in msg_data:
            if isinstance(item, tuple) and len(item) >= 2:
                raw_email = item[1]
                break
        if not raw_email:
            return {
                'success': False,
                'error': build_error_payload(
                    'ATTACHMENT_FETCH_FAILED',
                    '获取附件失败',
                    'IMAPFetchError',
                    502,
                    {
                        'provider': provider,
                        'folder': selected,
                        'message_id': str(message_id),
                    }
                )
            }

        msg = email.message_from_bytes(raw_email)
        attachment = get_message_attachment_by_id(msg, attachment_id)
        if not attachment:
            return {
                'success': False,
                'error': build_error_payload(
                    'ATTACHMENT_NOT_FOUND',
                    '附件不存在',
                    'NotFoundError',
                    404,
                    {'attachment_id': attachment_id}
                )
            }

        return {
            'success': True,
            'filename': attachment.get('name', 'attachment'),
            'content_type': attachment.get('content_type', 'application/octet-stream'),
            'content': attachment.get('content', b''),
        }
    except ImapMessageIdentityError as exc:
        return imap_identity_error_result(exc)
    except Exception as exc:
        return {
            'success': False,
            'error': build_error_payload(
                'IMAP_CONNECT_FAILED',
                sanitize_error_details(str(exc)) or 'IMAP 连接失败',
                'IMAPConnectError',
                502,
                ''
            )
        }
    finally:
        if mail:
            try:
                mail.logout()
            except Exception:
                pass


def parse_email_datetime(value: str) -> Optional[datetime]:
    """兼容旧共享全局名，实际实现位于 outlook_web.mail_datetime。"""
    return parse_mail_datetime(value)


def login_required(f):
    """登录验证装饰器"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not is_web_login_session_valid():
            if session.get('logged_in'):
                clear_web_login_session()
            if request.is_json or request.path.startswith('/api/'):
                return jsonify({'success': False, 'error': '请先登录', 'need_login': True}), 401
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    decorated_function._requires_login = True
    return decorated_function


def normalize_api_key(value: Any) -> str:
    """规范化 API Key，确保比较输入为稳定字符串。"""
    return str(value or '').strip()


def api_key_required(f):
    """API Key 验证装饰器（用于对外 API）"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        # 从 Header 或查询参数获取 API Key
        api_key = normalize_api_key(
            request.headers.get('X-API-Key')
            or request.args.get('api_key')
            or request.args.get('apikey')
        )
        if not api_key:
            return jsonify({'success': False, 'error': '缺少 API Key，请通过 Header X-API-Key 或查询参数 api_key 提供'}), 401

        # 验证 API Key
        stored_key = normalize_api_key(get_external_api_key())
        if not stored_key:
            return jsonify({'success': False, 'error': '未配置对外 API Key，请在系统设置中配置'}), 403

        if not secrets.compare_digest(api_key, stored_key):
            return jsonify({'success': False, 'error': 'API Key 无效'}), 401

        return f(*args, **kwargs)
    decorated_function._requires_api_key = True
    return decorated_function


def assert_endpoint_protection(endpoint: str, protection_attr: str, protection_name: str):
    """确保动态替换后的 endpoint 仍然保留必须的鉴权保护。"""
    view_func = app.view_functions.get(endpoint)
    if view_func is None:
        raise RuntimeError(f'Endpoint 未注册: {endpoint}')
    if not getattr(view_func, protection_attr, False):
        raise RuntimeError(f'Endpoint {endpoint} 缺少 {protection_name} 保护')


# ==================== Flask 路由 ====================
