"""Shared constants for AI reply."""

from __future__ import annotations

CONTEXT_SCOPE_CURRENT = 'current'
CONTEXT_SCOPE_CONTACT_LOCAL = 'contact_local'
CONTEXT_SCOPES = (CONTEXT_SCOPE_CURRENT, CONTEXT_SCOPE_CONTACT_LOCAL)

PROVIDER_GEMINI = 'gemini'
PROVIDER_DEEPSEEK = 'deepseek'
PROVIDER_OPENAI = 'openai'
PROVIDERS = (PROVIDER_GEMINI, PROVIDER_DEEPSEEK, PROVIDER_OPENAI)

DEFAULT_PROVIDER = PROVIDER_GEMINI
DEFAULT_GEMINI_MODEL = 'gemini-2.5-flash'
GEMINI_HYDROGEN_MODEL = 'gemini-4-hydrogen'
DEFAULT_DEEPSEEK_MODEL = 'deepseek-chat'
DEFAULT_OPENAI_MODEL = 'gpt-6-luna'
DEFAULT_MODELS = {
    PROVIDER_GEMINI: DEFAULT_GEMINI_MODEL,
    PROVIDER_DEEPSEEK: DEFAULT_DEEPSEEK_MODEL,
    PROVIDER_OPENAI: DEFAULT_OPENAI_MODEL,
}
OPENAI_API_BASE_URL = 'https://api.openai.com/v1'
DEFAULT_GEMINI_BASE_URL = 'https://generativelanguage.googleapis.com'
DEFAULT_DEEPSEEK_BASE_URL = 'https://api.deepseek.com'
DEFAULT_CLOUDFLARE_AI_BASE_URL = 'https://api.cloudflare.com/client/v4'
DEFAULT_CLEF_MODEL = 'clef-flash'
CLEF_MODELS = ('clef-flash', 'clef')
CLEF_MODEL_PATHS = {
    'clef-flash': '@cf/cloudflare/clef-flash',
    'clef': '@cf/cloudflare/clef',
}


def normalize_clef_model(value, *, default: str = DEFAULT_CLEF_MODEL) -> str:
    text = str(value or '').strip().lower()
    if not text:
        return default
    if text.startswith('@cf/cloudflare/'):
        text = text.rsplit('/', 1)[-1].strip()
    if text not in CLEF_MODELS:
        raise ValueError('Cloudflare Clef 模型必须是 clef-flash 或 clef')
    return text


# Hard limits for contact_local history (local-only; not user-configurable).
# Cap is a safety ceiling for prompt size; AI never fetches remote IMAP/Graph.
HISTORY_MAX_MESSAGES = 500
HISTORY_BODY_MAX_CHARS = 3000

RISK_LEVELS = ('green', 'yellow', 'red')
INTENTS = (
    'refund',
    'complaint',
    'shipping_status',
    'delivery_delay',
    'account_access',
    'verification',
    'billing',
    'general_question',
    'unknown',
)

REFINE_MODES = ('shorter', 'politer', 'regenerate', 'custom', 'translate_zh', 'translate')

SETTING_ENABLED = 'ai_reply_enabled'
SETTING_AUTO_PRECHECK_ENABLED = 'ai_auto_precheck_enabled'
SETTING_PROVIDER = 'ai_reply_provider'
SETTING_MODEL = 'ai_reply_model'
SETTING_GEMINI_API_KEY = 'ai_reply_gemini_api_key'
SETTING_DEEPSEEK_API_KEY = 'ai_reply_deepseek_api_key'
SETTING_OPENAI_API_KEY = 'ai_reply_openai_api_key'
SETTING_OPENAI_BASE_URL = 'ai_reply_openai_base_url'
SETTING_OPENAI_REMARK = 'ai_reply_openai_remark'
SETTING_OPENAI_GENERATION = 'ai_reply_openai_generation'
SETTING_DEEPSEEK_GENERATION = 'ai_reply_deepseek_generation'
SETTING_GEMINI_REMARK = 'ai_reply_gemini_remark'
SETTING_DEEPSEEK_REMARK = 'ai_reply_deepseek_remark'
SETTING_GEMINI_BASE_URL = 'ai_reply_gemini_base_url'
SETTING_GEMINI_HYDROGEN = 'ai_reply_gemini_hydrogen'
SETTING_DEEPSEEK_BASE_URL = 'ai_reply_deepseek_base_url'
SETTING_GEMINI_SOCKS5 = 'ai_reply_gemini_socks5'
SETTING_SYSTEM_PERSONA = 'ai_reply_system_persona'
SETTING_QUICK_INSTRUCTIONS = 'ai_reply_quick_instructions'
SETTING_ORDER_API_BASE_URL = 'ai_reply_order_api_base_url'
SETTING_ORDER_API_KEY = 'ai_reply_order_api_key'
SETTING_CLOUDFLARE_ACCOUNT_ID = 'ai_reply_cloudflare_account_id'
SETTING_CLOUDFLARE_API_TOKEN = 'ai_reply_cloudflare_api_token'
SETTING_CLOUDFLARE_MODEL = 'ai_reply_cloudflare_model'
SETTING_CLOUDFLARE_REMARK = 'ai_reply_cloudflare_remark'

PRECHECK_CUSTOMER_THRESHOLD = 0.6
PRECHECK_BODY_MAX_CHARS = 4000
PRECHECK_FOLDERS = ('inbox', 'junkemail')
PRECHECK_FOLDER_ALIASES = {
    'inbox': 'inbox',
    'junkemail': 'junkemail',
    'junk': 'junkemail',
    'spam': 'junkemail',
}
PRECHECK_DECISION_SKIPPED_NOTIFICATION = 'skipped_notification'
PRECHECK_DECISION_NOT_CUSTOMER = 'not_customer'
PRECHECK_DECISION_CUSTOMER_ANALYZED = 'customer_analyzed'
PRECHECK_DECISION_MISSING_CLEF = 'missing_clef'
PRECHECK_DECISION_FAILED = 'failed'
PRECHECK_CUSTOMER_QUESTIONS = {
    'is_customer': {
        'type': 'noul',
        'instructions': (
            'Is this a real customer message that needs a human customer-service reply? '
            'Exclude marketing, shipping notifications, receipts, and automated system mail.'
        ),
    },
}

# Used when the setting has never been saved. An explicit empty list stays empty.
DEFAULT_QUICK_INSTRUCTIONS = (
    {'label': '指令一', 'text': '根据邮箱和姓名无法匹配订单'},
)
QUICK_INSTRUCTION_MAX_COUNT = 12
QUICK_INSTRUCTION_MAX_CHARS = 500
QUICK_INSTRUCTION_LABEL_MAX_CHARS = 24

ANALYSIS_JSON_SCHEMA = {
    'type': 'object',
    'required': [
        'sourceLanguage',
        'summaryZh',
        'intent',
        'riskLevel',
        'riskReasons',
        'matchedRuleIds',
        'matchedKnowledgeIds',
        'missingFacts',
        'internalAdviceZh',
        'replyLanguage',
        'replyText',
        'replyTextZh',
        'confidence',
        'requiresHumanConfirmation',
    ],
    'properties': {
        'sourceLanguage': {'type': 'string'},
        'summaryZh': {'type': 'string'},
        'intent': {'type': 'string'},
        'riskLevel': {'type': 'string'},
        'riskReasons': {'type': 'array', 'items': {'type': 'string'}},
        'matchedRuleIds': {'type': 'array', 'items': {'type': 'string'}},
        'matchedKnowledgeIds': {'type': 'array', 'items': {'type': 'string'}},
        'missingFacts': {'type': 'array', 'items': {'type': 'string'}},
        'internalAdviceZh': {'type': 'string'},
        'replyLanguage': {'type': 'string'},
        'replyText': {'type': 'string'},
        'replyTextZh': {'type': 'string'},
        'confidence': {'type': 'number'},
        'requiresHumanConfirmation': {'type': 'boolean'},
    },
}

REFINED_REPLY_SCHEMA = {
    'type': 'object',
    'required': ['replyText', 'replyTextZh', 'replyLanguage'],
    'properties': {
        'replyText': {'type': 'string'},
        'replyTextZh': {'type': 'string'},
        'replyLanguage': {'type': 'string'},
    },
}

ANALYSIS_JSON_EXAMPLE = {
    'sourceLanguage': 'en',
    'summaryZh': '对方询问订单或问题进展。',
    'intent': 'general_question',
    'riskLevel': 'green',
    'riskReasons': [],
    'matchedRuleIds': [],
    'matchedKnowledgeIds': [],
    'missingFacts': [],
    'internalAdviceZh': '核对事实后再回复。',
    'replyLanguage': 'en',
    'replyText': 'Thanks for your message. I will check and get back to you shortly.',
    'replyTextZh': '感谢您的留言。我会核实后尽快回复您。',
    'confidence': 0.8,
    'requiresHumanConfirmation': False,
}
