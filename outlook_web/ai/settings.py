"""AI reply settings helpers (backed by app settings table)."""

from __future__ import annotations

import json
import re
from typing import Any, Callable, Dict, Optional
from urllib.parse import urlsplit

from outlook_web.ai.constants import (
    DEFAULT_CLEF_MODEL,
    DEFAULT_DEEPSEEK_BASE_URL,
    DEFAULT_MODELS,
    DEFAULT_GEMINI_BASE_URL,
    DEFAULT_PROVIDER,
    GEMINI_HYDROGEN_MODEL,
    OPENAI_API_BASE_URL,
    PROVIDER_DEEPSEEK,
    PROVIDER_GEMINI,
    PROVIDER_OPENAI,
    PROVIDERS,
    SETTING_AUTO_PRECHECK_ENABLED,
    SETTING_CLOUDFLARE_ACCOUNT_ID,
    SETTING_CLOUDFLARE_API_TOKEN,
    SETTING_CLOUDFLARE_MODEL,
    SETTING_CLOUDFLARE_REMARK,
    SETTING_DEEPSEEK_API_KEY,
    SETTING_DEEPSEEK_BASE_URL,
    SETTING_DEEPSEEK_GENERATION,
    SETTING_ENABLED,
    SETTING_GEMINI_API_KEY,
    SETTING_GEMINI_BASE_URL,
    SETTING_GEMINI_HYDROGEN,
    SETTING_GEMINI_REMARK,
    SETTING_GEMINI_SOCKS5,
    SETTING_MODEL,
    SETTING_OPENAI_API_KEY,
    SETTING_OPENAI_BASE_URL,
    SETTING_OPENAI_GENERATION,
    SETTING_OPENAI_REMARK,
    SETTING_ORDER_API_BASE_URL,
    SETTING_ORDER_API_KEY,
    SETTING_PROVIDER,
    SETTING_DEEPSEEK_REMARK,
    SETTING_QUICK_INSTRUCTIONS,
    SETTING_SYSTEM_PERSONA,
    DEFAULT_QUICK_INSTRUCTIONS,
    QUICK_INSTRUCTION_LABEL_MAX_CHARS,
    QUICK_INSTRUCTION_MAX_CHARS,
    QUICK_INSTRUCTION_MAX_COUNT,
    normalize_clef_model,
)


DEFAULT_GEMINI_HYDROGEN = {
    'thinking_level': 'medium',
    'translation_thinking_level': 'low',
    'max_output_tokens': 16384,
}
GEMINI_HYDROGEN_THINKING_LEVELS = ('low', 'medium', 'high', 'xhigh')

DEFAULT_OPENAI_GENERATION = {
    'reasoning_effort': 'medium',
    'translation_reasoning_effort': 'low',
    'max_output_tokens': 16384,
}
DEFAULT_DEEPSEEK_GENERATION = {
    'reasoning_effort': 'high',
    'translation_reasoning_effort': 'low',
    'max_output_tokens': 16384,
}
DEEPSEEK_GENERATION_MODELS = ('deepseek-flash', 'deepseek-v4-flash', 'deepseek-v4-pro')
_GPT6_EFFORTS = ('low', 'medium', 'high', 'xhigh', 'max')
_GPT6_OPTIONAL_REASONING = ('none', *_GPT6_EFFORTS)
_GPT5_EFFORTS = ('minimal', 'low', 'medium', 'high')
# Official model capabilities. An unknown model ID delegates reasoning to the endpoint.
OPENAI_MODEL_EFFORTS = {
    'gpt-6-luna': _GPT6_OPTIONAL_REASONING,
    'gpt-6-sol': _GPT6_OPTIONAL_REASONING,
    'gpt-6-astra': _GPT6_EFFORTS,
    'gpt-6.1-terra': _GPT6_OPTIONAL_REASONING,
    'gpt-6.2-sol': _GPT6_EFFORTS,
    'gpt-6.2-astra': _GPT6_EFFORTS,
    'gpt-5': _GPT5_EFFORTS,
    'gpt-5-mini': _GPT5_EFFORTS,
    'gpt-5-nano': _GPT5_EFFORTS,
    'gpt-5.4-mini': ('none', 'low', 'medium', 'high', 'xhigh'),
}
_EFFORT_FIELDS = ('reasoning_effort', 'translation_reasoning_effort')


def openai_model_efforts(model: str) -> tuple:
    alias = re.sub(r'-\d{4}-\d{2}-\d{2}$', '', str(model or '').strip().lower())
    return OPENAI_MODEL_EFFORTS.get(alias, ())


def _validate_generation(value, saved, defaults, levels, limit, label):
    if not isinstance(value, dict):
        raise ValueError(f'{label} 生成参数必须是对象')
    generation = {**(saved or defaults)}
    for field in _EFFORT_FIELDS:
        if field in value:
            effort = value[field]
            if effort not in levels:
                raise ValueError(f'{label} 思考等级无效')
            generation[field] = effort
    tokens = value.get('max_output_tokens', generation['max_output_tokens'])
    if type(tokens) is not int or not 1024 <= tokens <= limit:
        raise ValueError(f'{label} 最大输出 Token 必须是 1024–{limit} 的整数')
    generation['max_output_tokens'] = tokens
    return generation


def validate_openai_generation(value: Any, saved=None) -> Dict[str, Any]:
    return _validate_generation(
        value, saved, DEFAULT_OPENAI_GENERATION, (*_GPT6_OPTIONAL_REASONING, 'minimal', 'default'), 128000, 'OpenAI',
    )


def validate_deepseek_generation(value: Any, saved=None) -> Dict[str, Any]:
    return _validate_generation(
        value, saved, DEFAULT_DEEPSEEK_GENERATION, ('none', 'low', 'high', 'max', 'default'), 393216, 'DeepSeek',
    )


def _load_generation(get_setting, key, validate):
    try:
        return validate(json.loads(get_setting(key, '') or '{}'))
    except ValueError:
        return validate({})


def validate_gemini_hydrogen(
    value: Any, *, default_translation_level: str = DEFAULT_GEMINI_HYDROGEN['translation_thinking_level'],
) -> Dict[str, Any]:
    if not isinstance(value, dict):
        raise ValueError('Hydrogen 参数必须是对象')
    level = value.get('thinking_level')
    if level not in GEMINI_HYDROGEN_THINKING_LEVELS:
        raise ValueError('Hydrogen 智能回复思考等级必须是 low、medium、high 或 xhigh')
    translation_level = value.get('translation_thinking_level', default_translation_level)
    if translation_level not in GEMINI_HYDROGEN_THINKING_LEVELS:
        raise ValueError('Hydrogen AI 翻译思考等级必须是 low、medium、high 或 xhigh')
    tokens = value.get('max_output_tokens')
    if type(tokens) is not int or not 1024 <= tokens <= 65536:
        raise ValueError('Hydrogen 最大输出 Token 必须是 1024–65536 的整数')
    return {
        'thinking_level': level,
        'translation_thinking_level': translation_level,
        'max_output_tokens': tokens,
    }


def _load_gemini_hydrogen(get_setting: Callable[[str, str], str]) -> Dict[str, Any]:
    try:
        return validate_gemini_hydrogen(json.loads(get_setting(SETTING_GEMINI_HYDROGEN, '') or 'null'))
    except ValueError:
        return DEFAULT_GEMINI_HYDROGEN.copy()


def _truthy(value: Any) -> bool:
    return str(value or '').strip().lower() in ('1', 'true', 'yes', 'on')


def parse_socks5(value: Any) -> Dict[str, Any]:
    if isinstance(value, dict):
        data = value
    else:
        text = str(value or '').strip()
        if not text:
            return {
                'enabled': False,
                'hostname': '',
                'port': 0,
                'username': '',
                'password': '',
                'has_password': False,
            }
        try:
            data = json.loads(text)
        except Exception:
            data = {}
    if not isinstance(data, dict):
        data = {}
    password = str(data.get('password') or '')
    try:
        port = int(data.get('port') or 0)
    except (TypeError, ValueError):
        port = 0
    return {
        'enabled': bool(data.get('enabled')),
        'hostname': str(data.get('hostname') or data.get('host') or '').strip(),
        'port': port,
        'username': str(data.get('username') or '').strip(),
        'password': password,
        'has_password': bool(password),
    }


def _default_quick_instructions() -> list:
    return [dict(item) for item in DEFAULT_QUICK_INSTRUCTIONS]


def _default_quick_instruction_label(index: int) -> str:
    numerals = '一二三四五六七八九十'
    if 0 <= index < len(numerals):
        return f'指令{numerals[index]}'
    return f'指令{index + 1}'


def normalize_quick_instructions(value: Any) -> list:
    """Return {label, text} items. Blank/missing uses the built-in default; [] is explicit empty."""
    if value is None:
        return _default_quick_instructions()
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return _default_quick_instructions()
        try:
            parsed = json.loads(text)
        except Exception:
            parsed = [part.strip() for part in text.splitlines() if part.strip()]
    else:
        parsed = value
    if not isinstance(parsed, list):
        return _default_quick_instructions()
    result = []
    for item in parsed:
        if isinstance(item, dict):
            instruction = str(item.get('text') or item.get('instruction') or '').strip()
            label = str(item.get('label') or '').strip()
        else:
            instruction = str(item or '').strip()
            label = ''
        if not instruction:
            continue
        if not label:
            label = _default_quick_instruction_label(len(result))
        result.append({
            'label': label[:QUICK_INSTRUCTION_LABEL_MAX_CHARS],
            'text': instruction[:QUICK_INSTRUCTION_MAX_CHARS],
        })
        if len(result) >= QUICK_INSTRUCTION_MAX_COUNT:
            break
    return result


def is_auto_precheck_enabled(get_setting: Callable[[str, str], str]) -> bool:
    return _truthy(get_setting(SETTING_AUTO_PRECHECK_ENABLED, 'true'))


def normalize_openai_base_url(value: Any) -> str:
    url = str(value or '').strip().rstrip('/')
    if not url:
        return OPENAI_API_BASE_URL
    try:
        parsed = urlsplit(url)
        port = parsed.port
    except ValueError as exc:
        raise ValueError('OpenAI Base URL 格式无效') from exc
    if (
        parsed.scheme not in ('http', 'https') or not parsed.hostname
        or parsed.username is not None or parsed.password is not None
        or '?' in url or '#' in url or '\\' in url or any(char.isspace() for char in url)
        or port == 0
    ):
        raise ValueError('OpenAI Base URL 必须是 HTTP 或 HTTPS API 地址，不含账号、查询参数或片段')
    return url if parsed.path else f'{url}/v1'


def normalize_order_api_base_url(value: Any) -> str:
    url = str(value or '').strip().rstrip('/')
    if not url:
        return ''
    try:
        parsed = urlsplit(url)
        port = parsed.port
    except ValueError as exc:
        raise ValueError('订单接口地址格式无效') from exc
    if (
        parsed.scheme not in ('http', 'https') or not parsed.hostname
        or parsed.username is not None or parsed.password is not None
        or parsed.query or parsed.fragment or parsed.path not in ('', '/')
        or '\\' in url or any(char.isspace() for char in url)
        or port == 0
    ):
        raise ValueError('订单接口地址必须是站点根地址，使用 HTTP 或 HTTPS，不含账号、路径、查询参数或片段')
    return url


def get_ai_reply_settings(
    *,
    get_setting: Callable[[str, str], str],
    get_setting_decrypted: Callable[[str, str], str],
) -> Dict[str, Any]:
    provider = str(get_setting(SETTING_PROVIDER, DEFAULT_PROVIDER) or DEFAULT_PROVIDER).strip().lower()
    if provider not in PROVIDERS:
        provider = DEFAULT_PROVIDER
    model = str(get_setting(SETTING_MODEL, '') or '').strip()
    if not model:
        model = DEFAULT_MODELS[provider]

    gemini_key = get_setting_decrypted(SETTING_GEMINI_API_KEY, '') or ''
    deepseek_key = get_setting_decrypted(SETTING_DEEPSEEK_API_KEY, '') or ''
    openai_key = get_setting_decrypted(SETTING_OPENAI_API_KEY, '') or ''
    cloudflare_token = get_setting_decrypted(SETTING_CLOUDFLARE_API_TOKEN, '') or ''
    order_api_key = get_setting_decrypted(SETTING_ORDER_API_KEY, '') or ''
    socks = parse_socks5(get_setting_decrypted(SETTING_GEMINI_SOCKS5, '') or get_setting(SETTING_GEMINI_SOCKS5, ''))
    try:
        cloudflare_model = normalize_clef_model(get_setting(SETTING_CLOUDFLARE_MODEL, DEFAULT_CLEF_MODEL))
    except ValueError:
        cloudflare_model = DEFAULT_CLEF_MODEL
    cloudflare_account_id = str(get_setting(SETTING_CLOUDFLARE_ACCOUNT_ID, '') or '').strip()
    public_socks = {
        'enabled': socks['enabled'],
        'hostname': socks['hostname'],
        'port': socks['port'],
        'username': socks['username'],
        'has_password': socks['has_password'],
    }

    return {
        'enabled': _truthy(get_setting(SETTING_ENABLED, 'false')),
        'auto_precheck_enabled': is_auto_precheck_enabled(get_setting),
        'provider': provider,
        'model': model,
        'gemini_base_url': str(get_setting(SETTING_GEMINI_BASE_URL, DEFAULT_GEMINI_BASE_URL) or DEFAULT_GEMINI_BASE_URL).strip(),
        'gemini_hydrogen': _load_gemini_hydrogen(get_setting),
        'openai_generation': _load_generation(get_setting, SETTING_OPENAI_GENERATION, validate_openai_generation),
        'deepseek_generation': _load_generation(get_setting, SETTING_DEEPSEEK_GENERATION, validate_deepseek_generation),
        'deepseek_base_url': str(get_setting(SETTING_DEEPSEEK_BASE_URL, DEFAULT_DEEPSEEK_BASE_URL) or DEFAULT_DEEPSEEK_BASE_URL).strip(),
        'openai_base_url': str(get_setting(SETTING_OPENAI_BASE_URL, OPENAI_API_BASE_URL) or OPENAI_API_BASE_URL).strip(),
        'openai_remark': str(get_setting(SETTING_OPENAI_REMARK, '') or ''),
        'system_persona': str(get_setting(SETTING_SYSTEM_PERSONA, '') or ''),
        'quick_instructions': normalize_quick_instructions(get_setting(SETTING_QUICK_INSTRUCTIONS, '')),
        'gemini_api_key_configured': bool(gemini_key),
        'deepseek_api_key_configured': bool(deepseek_key),
        'openai_api_key_configured': bool(openai_key),
        'gemini_api_key_masked': '********' if gemini_key else '',
        'deepseek_api_key_masked': '********' if deepseek_key else '',
        'gemini_remark': str(get_setting(SETTING_GEMINI_REMARK, '') or ''),
        'deepseek_remark': str(get_setting(SETTING_DEEPSEEK_REMARK, '') or ''),
        'gemini_socks5': public_socks,
        'cloudflare_account_id': cloudflare_account_id,
        'cloudflare_model': cloudflare_model,
        'cloudflare_remark': str(get_setting(SETTING_CLOUDFLARE_REMARK, '') or ''),
        'cloudflare_api_token_configured': bool(cloudflare_token),
        'cloudflare_api_token_masked': '********' if cloudflare_token else '',
        'cloudflare_clef_configured': bool(cloudflare_account_id and cloudflare_token),
        'order_api_base_url': str(get_setting(SETTING_ORDER_API_BASE_URL, '') or '').strip(),
        'order_api_key_configured': bool(order_api_key),
        'order_api_key': order_api_key,
        # Internal secrets for callers that need them (routes strip before JSON).
        'gemini_api_key': gemini_key,
        'deepseek_api_key': deepseek_key,
        'openai_api_key': openai_key,
        'cloudflare_api_token': cloudflare_token,
        'gemini_socks5_full': socks,
    }


def public_ai_reply_settings(settings: Dict[str, Any]) -> Dict[str, Any]:
    return {
        'enabled': bool(settings.get('enabled')),
        'provider': settings.get('provider'),
        'model': settings.get('model'),
        'gemini_base_url': settings.get('gemini_base_url'),
        'deepseek_base_url': settings.get('deepseek_base_url'),
        'system_persona': settings.get('system_persona'),
        'quick_instructions': list(settings.get('quick_instructions') or []),
        'gemini_api_key_configured': bool(settings.get('gemini_api_key_configured')),
        'deepseek_api_key_configured': bool(settings.get('deepseek_api_key_configured')),
        'openai_api_key_configured': bool(settings.get('openai_api_key_configured')),
        'gemini_api_key_masked': settings.get('gemini_api_key_masked') or '',
        'deepseek_api_key_masked': settings.get('deepseek_api_key_masked') or '',
        'gemini_socks5': settings.get('gemini_socks5') or {
            'enabled': False,
            'hostname': '',
            'port': 0,
            'username': '',
            'has_password': False,
        },
        'cloudflare_account_id': str(settings.get('cloudflare_account_id') or '').strip(),
        'cloudflare_model': settings.get('cloudflare_model') or DEFAULT_CLEF_MODEL,
        'cloudflare_api_token_configured': bool(settings.get('cloudflare_api_token_configured')),
        'cloudflare_api_token_masked': settings.get('cloudflare_api_token_masked') or '',
        'cloudflare_clef_configured': bool(settings.get('cloudflare_clef_configured')),
    }


def admin_ai_reply_settings(settings: Dict[str, Any]) -> Dict[str, Any]:
    """Admin page only: include decrypted keys and provider remarks."""
    payload = public_ai_reply_settings(settings)
    payload['auto_precheck_enabled'] = settings.get('auto_precheck_enabled', True)
    payload['gemini_api_key'] = str(settings.get('gemini_api_key') or '')
    payload['gemini_hydrogen'] = settings.get('gemini_hydrogen') or DEFAULT_GEMINI_HYDROGEN.copy()
    payload['deepseek_api_key'] = str(settings.get('deepseek_api_key') or '')
    payload['openai_api_key'] = str(settings.get('openai_api_key') or '')
    payload['openai_generation'] = settings.get('openai_generation') or DEFAULT_OPENAI_GENERATION.copy()
    payload['deepseek_generation'] = settings.get('deepseek_generation') or DEFAULT_DEEPSEEK_GENERATION.copy()
    payload['gemini_remark'] = str(settings.get('gemini_remark') or '')
    payload['deepseek_remark'] = str(settings.get('deepseek_remark') or '')
    payload['openai_base_url'] = settings.get('openai_base_url') or OPENAI_API_BASE_URL
    payload['openai_remark'] = str(settings.get('openai_remark') or '')
    payload['cloudflare_api_token'] = str(settings.get('cloudflare_api_token') or '')
    payload['cloudflare_remark'] = str(settings.get('cloudflare_remark') or '')
    payload['order_api_base_url'] = str(settings.get('order_api_base_url') or '')
    payload['order_api_key'] = str(settings.get('order_api_key') or '')
    payload['order_api_key_configured'] = bool(settings.get('order_api_key_configured'))
    return payload


def resolve_runtime_credentials(settings: Dict[str, Any], provider: Optional[str] = None) -> Dict[str, Any]:
    provider_name = str(provider or settings.get('provider') or DEFAULT_PROVIDER).strip().lower()
    if provider_name not in PROVIDERS:
        raise ValueError('无效的 AI 提供商')
    model = str(settings.get('model') or '').strip()
    provider_label = {
        PROVIDER_GEMINI: 'Gemini',
        PROVIDER_DEEPSEEK: 'DeepSeek',
        PROVIDER_OPENAI: 'OpenAI',
    }[provider_name]
    model = model or DEFAULT_MODELS[provider_name]
    api_key = str(settings.get(f'{provider_name}_api_key') or '')
    if not api_key:
        raise ValueError(f'未配置 {provider_label} API Key')
    credentials = {
        'provider': provider_name,
        'model': model,
        'api_key': api_key,
        'gemini_base_url': settings.get('gemini_base_url') or DEFAULT_GEMINI_BASE_URL,
        'deepseek_base_url': settings.get('deepseek_base_url') or DEFAULT_DEEPSEEK_BASE_URL,
        'openai_base_url': settings.get('openai_base_url') or OPENAI_API_BASE_URL,
        'gemini_socks5': settings.get('gemini_socks5_full') or parse_socks5(settings.get('gemini_socks5')),
        'system_persona': settings.get('system_persona') or '',
    }
    credentials['on_model_usage'] = settings.get('on_model_usage')
    if provider_name == PROVIDER_OPENAI:
        credentials['openai_generation'] = {
            **DEFAULT_OPENAI_GENERATION, **(settings.get('openai_generation') or {}),
        }
    if provider_name == PROVIDER_DEEPSEEK and model.lower() in DEEPSEEK_GENERATION_MODELS:
        credentials['deepseek_generation'] = {
            **DEFAULT_DEEPSEEK_GENERATION, **(settings.get('deepseek_generation') or {}),
        }
    if provider_name == PROVIDER_GEMINI and model.lower() == GEMINI_HYDROGEN_MODEL:
        credentials['gemini_hydrogen'] = {
            **DEFAULT_GEMINI_HYDROGEN,
            **(settings.get('gemini_hydrogen') or {}),
        }
    return credentials


def save_ai_reply_settings(
    data: Dict[str, Any],
    *,
    get_setting: Callable[[str, str], str],
    get_setting_decrypted: Callable[[str, str], str],
    set_setting: Callable[[str, str], bool],
    set_setting_encrypted: Callable[[str, str], bool],
) -> Dict[str, Any]:
    updated = []
    openai_base_url = normalize_openai_base_url(data['openai_base_url']) if 'openai_base_url' in data else None
    openai_generation = None
    if 'openai_generation' in data:
        openai_generation = validate_openai_generation(
            data['openai_generation'],
            saved=_load_generation(get_setting, SETTING_OPENAI_GENERATION, validate_openai_generation),
        )
    deepseek_generation = None
    if 'deepseek_generation' in data:
        deepseek_generation = validate_deepseek_generation(
            data['deepseek_generation'],
            saved=_load_generation(get_setting, SETTING_DEEPSEEK_GENERATION, validate_deepseek_generation),
        )
    hydrogen = None
    if 'gemini_hydrogen' in data:
        hydrogen = validate_gemini_hydrogen(
            data['gemini_hydrogen'],
            default_translation_level=_load_gemini_hydrogen(get_setting)['translation_thinking_level'],
        )

    if 'enabled' in data:
        value = 'true' if _truthy(data.get('enabled')) else 'false'
        if set_setting(SETTING_ENABLED, value):
            updated.append(SETTING_ENABLED)

    if 'auto_precheck_enabled' in data:
        value = 'true' if _truthy(data.get('auto_precheck_enabled')) else 'false'
        if set_setting(SETTING_AUTO_PRECHECK_ENABLED, value):
            updated.append(SETTING_AUTO_PRECHECK_ENABLED)

    if 'provider' in data:
        provider = str(data.get('provider') or '').strip().lower()
        if provider not in PROVIDERS:
            raise ValueError('provider 必须是 gemini、deepseek 或 openai')
        previous_provider = get_setting(SETTING_PROVIDER, DEFAULT_PROVIDER)
        if set_setting(SETTING_PROVIDER, provider):
            updated.append(SETTING_PROVIDER)
            if 'model' not in data and provider != previous_provider and set_setting(SETTING_MODEL, ''):
                updated.append(SETTING_MODEL)

    if 'model' in data:
        model = str(data.get('model') or '').strip()
        if set_setting(SETTING_MODEL, model):
            updated.append(SETTING_MODEL)

    if 'gemini_base_url' in data:
        if set_setting(SETTING_GEMINI_BASE_URL, str(data.get('gemini_base_url') or '').strip()):
            updated.append(SETTING_GEMINI_BASE_URL)

    if hydrogen is not None and set_setting(SETTING_GEMINI_HYDROGEN, json.dumps(hydrogen)):
        updated.append(SETTING_GEMINI_HYDROGEN)
    if openai_generation is not None and set_setting(SETTING_OPENAI_GENERATION, json.dumps(openai_generation)):
        updated.append(SETTING_OPENAI_GENERATION)
    if deepseek_generation is not None and set_setting(SETTING_DEEPSEEK_GENERATION, json.dumps(deepseek_generation)):
        updated.append(SETTING_DEEPSEEK_GENERATION)

    if 'deepseek_base_url' in data:
        if set_setting(SETTING_DEEPSEEK_BASE_URL, str(data.get('deepseek_base_url') or '').strip()):
            updated.append(SETTING_DEEPSEEK_BASE_URL)

    if openai_base_url is not None and set_setting(SETTING_OPENAI_BASE_URL, openai_base_url):
        updated.append(SETTING_OPENAI_BASE_URL)
    if 'openai_remark' in data and set_setting(SETTING_OPENAI_REMARK, str(data['openai_remark'] or '').strip()):
        updated.append(SETTING_OPENAI_REMARK)

    if 'system_persona' in data:
        if set_setting(SETTING_SYSTEM_PERSONA, str(data.get('system_persona') or '')):
            updated.append(SETTING_SYSTEM_PERSONA)

    if 'quick_instructions' in data:
        instructions = normalize_quick_instructions(data.get('quick_instructions'))
        # Persist an explicit list, including [], so a cleared config does not fall back to defaults.
        payload = json.dumps(instructions, ensure_ascii=False)
        if set_setting(SETTING_QUICK_INSTRUCTIONS, payload):
            updated.append(SETTING_QUICK_INSTRUCTIONS)

    if 'gemini_remark' in data:
        if set_setting(SETTING_GEMINI_REMARK, str(data.get('gemini_remark') or '')):
            updated.append(SETTING_GEMINI_REMARK)

    if 'deepseek_remark' in data:
        if set_setting(SETTING_DEEPSEEK_REMARK, str(data.get('deepseek_remark') or '')):
            updated.append(SETTING_DEEPSEEK_REMARK)

    if data.get('clear_gemini_api_key'):
        if set_setting_encrypted(SETTING_GEMINI_API_KEY, ''):
            updated.append(SETTING_GEMINI_API_KEY)
    elif 'gemini_api_key' in data:
        key = str(data.get('gemini_api_key') or '').strip()
        if key:
            if set_setting_encrypted(SETTING_GEMINI_API_KEY, key):
                updated.append(SETTING_GEMINI_API_KEY)

    if data.get('clear_openai_api_key'):
        if set_setting(SETTING_OPENAI_API_KEY, ''):
            updated.append(SETTING_OPENAI_API_KEY)
    elif data.get('openai_api_key'):
        key = str(data['openai_api_key']).strip()
        if key and key != '********' and set_setting_encrypted(SETTING_OPENAI_API_KEY, key):
            updated.append(SETTING_OPENAI_API_KEY)

    if data.get('clear_deepseek_api_key'):
        if set_setting_encrypted(SETTING_DEEPSEEK_API_KEY, ''):
            updated.append(SETTING_DEEPSEEK_API_KEY)
    elif 'deepseek_api_key' in data:
        key = str(data.get('deepseek_api_key') or '').strip()
        if key:
            if set_setting_encrypted(SETTING_DEEPSEEK_API_KEY, key):
                updated.append(SETTING_DEEPSEEK_API_KEY)

    if 'cloudflare_account_id' in data:
        if set_setting(SETTING_CLOUDFLARE_ACCOUNT_ID, str(data.get('cloudflare_account_id') or '').strip()):
            updated.append(SETTING_CLOUDFLARE_ACCOUNT_ID)

    if 'cloudflare_model' in data:
        model = normalize_clef_model(data.get('cloudflare_model'))
        if set_setting(SETTING_CLOUDFLARE_MODEL, model):
            updated.append(SETTING_CLOUDFLARE_MODEL)

    if 'cloudflare_remark' in data:
        if set_setting(SETTING_CLOUDFLARE_REMARK, str(data.get('cloudflare_remark') or '')):
            updated.append(SETTING_CLOUDFLARE_REMARK)

    if 'order_api_base_url' in data:
        if set_setting(SETTING_ORDER_API_BASE_URL, normalize_order_api_base_url(data.get('order_api_base_url'))):
            updated.append(SETTING_ORDER_API_BASE_URL)

    if data.get('clear_order_api_key'):
        if set_setting_encrypted(SETTING_ORDER_API_KEY, ''):
            updated.append(SETTING_ORDER_API_KEY)
    elif 'order_api_key' in data:
        key = str(data.get('order_api_key') or '').strip()
        if key and key != '********' and set_setting_encrypted(SETTING_ORDER_API_KEY, key):
            updated.append(SETTING_ORDER_API_KEY)

    if data.get('clear_cloudflare_api_token'):
        if set_setting_encrypted(SETTING_CLOUDFLARE_API_TOKEN, ''):
            updated.append(SETTING_CLOUDFLARE_API_TOKEN)
    elif 'cloudflare_api_token' in data:
        token = str(data.get('cloudflare_api_token') or '').strip()
        if token:
            if set_setting_encrypted(SETTING_CLOUDFLARE_API_TOKEN, token):
                updated.append(SETTING_CLOUDFLARE_API_TOKEN)

    if 'gemini_socks5' in data:
        incoming = data.get('gemini_socks5')
        current = parse_socks5(get_setting_decrypted(SETTING_GEMINI_SOCKS5, '') or get_setting(SETTING_GEMINI_SOCKS5, ''))
        parsed = parse_socks5(incoming)
        # Preserve password when UI sends empty password and has_password was true.
        if isinstance(incoming, dict) and not str(incoming.get('password') or '') and current.get('password'):
            if incoming.get('keep_password', True):
                parsed['password'] = current['password']
                parsed['has_password'] = True
        payload = {
            'enabled': parsed['enabled'],
            'hostname': parsed['hostname'],
            'port': parsed['port'],
            'username': parsed['username'],
            'password': parsed['password'],
        }
        if set_setting_encrypted(SETTING_GEMINI_SOCKS5, json.dumps(payload, ensure_ascii=False)):
            updated.append(SETTING_GEMINI_SOCKS5)

    return get_ai_reply_settings(get_setting=get_setting, get_setting_decrypted=get_setting_decrypted)
