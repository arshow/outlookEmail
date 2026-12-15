(() => {
    let csrfToken = null;
    let activeProvider = null;
    const modelByProvider = new Map();
    const openaiEfforts = {
        reasoning_effort: { id: 'openaiReasoningEffort', defaultValue: 'medium' },
        translation_reasoning_effort: { id: 'openaiTranslationEffort', defaultValue: 'low' },
    };
    let openaiEffortPreferences = {};

    function showToast(message, isError = false) {
        const el = document.getElementById('toast');
        if (!el) return;
        el.textContent = message;
        el.classList.toggle('error', !!isError);
        el.classList.add('show');
        setTimeout(() => el.classList.remove('show'), 2600);
    }

    async function ensureCsrf() {
        if (csrfToken) return csrfToken;
        const response = await fetch('/api/csrf-token', { credentials: 'same-origin', cache: 'no-store' });
        const data = await response.json();
        csrfToken = data.csrf_token || null;
        return csrfToken;
    }

    async function api(url, options = {}) {
        const opts = { credentials: 'same-origin', ...options };
        opts.headers = { ...(opts.headers || {}) };
        if (opts.method && opts.method.toUpperCase() !== 'GET') {
            const token = await ensureCsrf();
            if (token) opts.headers['X-CSRFToken'] = token;
            if (opts.body && !opts.headers['Content-Type']) {
                opts.headers['Content-Type'] = 'application/json';
            }
        }
        const response = await fetch(url, opts);
        const data = await response.json().catch(() => ({}));
        if (!response.ok || data.success === false) {
            throw new Error(data.error || `请求失败 (${response.status})`);
        }
        return data;
    }

    function switchTab(tab) {
        document.querySelectorAll('.ai-tab').forEach((btn) => {
            btn.classList.toggle('active', btn.dataset.tab === tab);
        });
        document.querySelectorAll('.ai-panel').forEach((panel) => {
            panel.classList.toggle('active', panel.id === `panel-${tab}`);
        });
        if (tab === 'billing') loadBilling().catch(err => showToast(err.message, true));
    }

    function formatCost(nanousd) {
        return new Intl.NumberFormat('zh-CN', {
            style: 'currency', currency: 'USD', maximumFractionDigits: 9,
        }).format(nanousd / 1e9);
    }

    async function loadBilling() {
        const data = await api('/api/ai/billing', { cache: 'no-store' });
        const rows = data.models || [];
        const body = document.getElementById('billingTableBody');
        body.replaceChildren();
        const priced = rows.filter(row => row.estimated_cost_nanousd !== null);
        const total = priced.reduce((sum, row) => sum + row.estimated_cost_nanousd, 0);
        const unpriced = rows.reduce((sum, row) => sum + row.unpriced_requests, 0);
        const estimate = priced.length ? formatCost(total) : '—';
        document.getElementById('billingSummary').textContent = rows.length
            ? `已估算费用 ${estimate} · 无报价调用 ${unpriced.toLocaleString('zh-CN')} 次`
            : '近 30 天暂无 AI 调用用量。';
        for (const row of rows) {
            const fields = [
                row.provider, row.model, row.requests, row.input_tokens, row.cached_tokens,
                row.cache_write_tokens, row.output_tokens,
                row.estimated_cost_nanousd === null ? '—' : formatCost(row.estimated_cost_nanousd),
                row.unpriced_requests,
            ];
            const tr = body.insertRow();
            for (const value of fields) {
                tr.insertCell().textContent = typeof value === 'number' ? value.toLocaleString('zh-CN') : value;
            }
        }
        const saved = document.getElementById('savedBillingRates');
        saved.replaceChildren();
        for (const rate of data.rates || []) {
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'btn';
            button.textContent = `${rate.provider} / ${rate.model}`;
            button.addEventListener('click', () => {
                const form = document.getElementById('billingRatesForm');
                for (const [key, value] of Object.entries(rate)) form.elements.namedItem(key).value = value;
            });
            saved.appendChild(button);
        }
    }

    async function saveBillingRates(event) {
        event.preventDefault();
        const payload = Object.fromEntries(new FormData(event.currentTarget));
        await api('/api/ai/billing/rates', { method: 'PUT', body: JSON.stringify(payload) });
        showToast('费率已保存');
        await loadBilling();
    }

    function splitCsv(value) {
        return String(value || '')
            .split(/[,，]/)
            .map((part) => part.trim())
            .filter(Boolean);
    }

    async function loadSettings() {
        const data = await api('/api/ai/settings');
        const s = data.settings || {};
        document.getElementById('aiEnabled').checked = !!s.enabled;
        document.getElementById('autoPrecheckEnabled').checked = s.auto_precheck_enabled !== false;
        document.getElementById('aiProvider').value = s.provider || 'gemini';
        document.getElementById('aiModel').value = s.model || '';
        activeProvider = document.getElementById('aiProvider').value;
        modelByProvider.set(activeProvider, s.model || '');
        document.getElementById('openaiApiKey').value = s.openai_api_key || '';
        document.getElementById('openaiBaseUrl').value = s.openai_base_url || '';
        document.getElementById('openaiRemark').value = s.openai_remark || '';
        document.getElementById('openaiKeyHint').textContent = s.openai_api_key_configured ? '已配置' : '未配置';
        document.getElementById('geminiHydrogenThinking').value = s.gemini_hydrogen.thinking_level;
        document.getElementById('geminiHydrogenTranslationThinking').value =
            s.gemini_hydrogen.translation_thinking_level;
        document.getElementById('geminiHydrogenTokens').value = s.gemini_hydrogen.max_output_tokens;
        const openaiGeneration = s.openai_generation || {};
        openaiEffortPreferences = { ...openaiGeneration };
        document.getElementById('openaiMaxOutputTokens').value = openaiGeneration.max_output_tokens ?? 16384;
        const deepseekGeneration = s.deepseek_generation || {};
        document.getElementById('deepseekReasoningEffort').value = deepseekGeneration.reasoning_effort ?? 'high';
        document.getElementById('deepseekTranslationEffort').value = deepseekGeneration.translation_reasoning_effort ?? 'low';
        document.getElementById('deepseekMaxOutputTokens').value = deepseekGeneration.max_output_tokens ?? 16384;
        renderGenerationSettings();
        document.getElementById('geminiBaseUrl').value = s.gemini_base_url || '';
        document.getElementById('deepseekBaseUrl').value = s.deepseek_base_url || '';
        document.getElementById('systemPersona').value = s.system_persona || '';
        document.getElementById('geminiApiKey').value = s.gemini_api_key || '';
        document.getElementById('deepseekApiKey').value = s.deepseek_api_key || '';
        document.getElementById('geminiRemark').value = s.gemini_remark || '';
        document.getElementById('deepseekRemark').value = s.deepseek_remark || '';
        document.getElementById('geminiKeyHint').textContent = s.gemini_api_key ? '已配置' : '未配置';
        document.getElementById('deepseekKeyHint').textContent = s.deepseek_api_key ? '已配置' : '未配置';
        const socks = s.gemini_socks5 || {};
        document.getElementById('geminiSocksEnabled').checked = !!socks.enabled;
        renderGeminiProxyStatus();
        document.getElementById('geminiSocksHost').value = socks.hostname || '';
        document.getElementById('geminiSocksPort').value = socks.port || '';
        document.getElementById('geminiSocksUser').value = socks.username || '';
        document.getElementById('geminiSocksPass').value = '';
        document.getElementById('geminiSocksPassHint').textContent = socks.has_password ? '已保存密码' : '未设置密码';
        document.getElementById('clefAccountId').value = s.cloudflare_account_id || '';
        document.getElementById('clefModel').value = s.cloudflare_model || 'clef-flash';
        document.getElementById('clefApiToken').value = s.cloudflare_api_token || '';
        document.getElementById('clefRemark').value = s.cloudflare_remark || '';
        document.getElementById('clefTokenHint').textContent = s.cloudflare_api_token_configured ? '已配置' : '未配置';
        document.getElementById('orderApiBaseUrl').value = s.order_api_base_url || '';
        document.getElementById('orderApiKey').value = s.order_api_key || '';
        document.getElementById('orderApiKeyHint').textContent = s.order_api_key_configured ? '已配置' : '未配置';
        renderQuickInstructionEditor(s.quick_instructions);
    }

    function quickInstructionFallbackLabel(index) {
        const numerals = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十'];
        return numerals[index] ? `指令${numerals[index]}` : `指令${index + 1}`;
    }

    function renderQuickInstructionEditor(items) {
        const list = document.getElementById('quickInstructionList');
        if (!list) return;
        const values = Array.isArray(items) ? items : [];
        list.replaceChildren();
        if (!values.length) {
            appendQuickInstructionRow({ label: '', text: '' });
            return;
        }
        values.forEach((item, index) => appendQuickInstructionRow(item, index));
    }

    function appendQuickInstructionRow(item = {}, index = null) {
        const list = document.getElementById('quickInstructionList');
        if (!list) return;
        const rowIndex = index == null ? list.querySelectorAll('.quick-instruction-row').length : index;
        const source = item && typeof item === 'object' ? item : { text: item };
        const row = document.createElement('div');
        row.className = 'quick-instruction-row';
        const label = document.createElement('input');
        label.type = 'text';
        label.className = 'quick-instruction-label';
        label.maxLength = 24;
        label.placeholder = quickInstructionFallbackLabel(rowIndex);
        label.value = String(source.label || '');
        const input = document.createElement('textarea');
        input.className = 'quick-instruction-text';
        input.placeholder = '写下点击后填入回复窗口的指令';
        input.value = String(source.text || source.instruction || (typeof item === 'string' ? item : '') || '');
        const removeBtn = document.createElement('button');
        removeBtn.type = 'button';
        removeBtn.className = 'btn';
        removeBtn.textContent = '删除';
        removeBtn.addEventListener('click', () => {
            row.remove();
            if (!list.querySelector('.quick-instruction-row')) {
                appendQuickInstructionRow({ label: '', text: '' });
            }
        });
        row.append(label, input, removeBtn);
        list.appendChild(row);
    }

    function collectQuickInstructions() {
        return Array.from(document.querySelectorAll('#quickInstructionList .quick-instruction-row'))
            .map((row) => ({
                label: row.querySelector('.quick-instruction-label')?.value.trim() || '',
                text: row.querySelector('.quick-instruction-text')?.value.trim() || '',
            }))
            .filter((item) => item.text);
    }

    function usesHydrogen() {
        return document.getElementById('aiProvider').value === 'gemini' &&
            document.getElementById('aiModel').value.trim().toLowerCase() === 'gemini-4-hydrogen';
    }

    function renderGenerationSettings() {
        const group = document.getElementById('openaiGenerationGroup');
        const modelInput = activeProvider === 'openai' ? document.getElementById('aiModel').value : modelByProvider.get('openai');
        const defaultModel = document.querySelector('#aiProvider option[value="openai"]').dataset.defaultModel;
        const model = (modelInput?.trim() || defaultModel)
            .toLowerCase().replace(/-\d{4}-\d{2}-\d{2}$/, '');
        const modelEfforts = JSON.parse(group.dataset.modelEfforts);
        const levels = Object.hasOwn(modelEfforts, model) ? modelEfforts[model] : [];
        document.getElementById('openaiReasoningHint').hidden = levels.length > 0;
        for (const [field, config] of Object.entries(openaiEfforts)) {
            const select = document.getElementById(config.id);
            select.replaceChildren(new Option('由模型决定', 'default'));
            for (const level of levels) {
                select.add(new Option(level === config.defaultValue ? `${level}（默认）` : level, level));
            }
            const saved = openaiEffortPreferences[field];
            select.disabled = levels.length === 0;
            select.value = select.disabled || saved === 'default' ? 'default'
                : levels.includes(saved) ? saved : config.defaultValue;
        }
    }

    function collectOpenaiGeneration() {
        const tokens = document.getElementById('openaiMaxOutputTokens').valueAsNumber;
        if (!Number.isInteger(tokens) || tokens < 1024 || tokens > 128000) {
            throw new Error('OpenAI 最大输出 Token 必须是 1024–128000 的整数');
        }
        const generation = { max_output_tokens: tokens };
        for (const [field, config] of Object.entries(openaiEfforts)) {
            const select = document.getElementById(config.id);
            if (!select.disabled) generation[field] = select.value;
        }
        return { openai_generation: generation };
    }

    function collectDeepseekGeneration() {
        const tokens = document.getElementById('deepseekMaxOutputTokens').valueAsNumber;
        if (!Number.isInteger(tokens) || tokens < 1024 || tokens > 393216) {
            throw new Error('DeepSeek 最大输出 Token 必须是 1024–393216 的整数');
        }
        return {
            deepseek_generation: {
                reasoning_effort: document.getElementById('deepseekReasoningEffort').value,
                translation_reasoning_effort: document.getElementById('deepseekTranslationEffort').value,
                max_output_tokens: tokens,
            },
        };
    }

    function renderGeminiProxyStatus() {
        const enabled = document.getElementById('geminiSocksEnabled').checked;
        document.getElementById('geminiSocksStatus').textContent = enabled ? '开启' : '关闭';
    }

    function collectHydrogenSettings() {
        const tokens = document.getElementById('geminiHydrogenTokens').valueAsNumber;
        if (!Number.isInteger(tokens) || tokens < 1024 || tokens > 65536) {
            throw new Error('Hydrogen 最大输出 Token 必须是 1024–65536 的整数');
        }
        return {
            gemini_hydrogen: {
                thinking_level: document.getElementById('geminiHydrogenThinking').value,
                translation_thinking_level: document.getElementById('geminiHydrogenTranslationThinking').value,
                max_output_tokens: tokens,
            },
        };
    }

    async function saveSettings(extra = {}) {
        const payload = {
            enabled: document.getElementById('aiEnabled').checked,
            auto_precheck_enabled: document.getElementById('autoPrecheckEnabled').checked,
            provider: document.getElementById('aiProvider').value,
            model: document.getElementById('aiModel').value.trim(),
            gemini_base_url: document.getElementById('geminiBaseUrl').value.trim(),
            deepseek_base_url: document.getElementById('deepseekBaseUrl').value.trim(),
            openai_base_url: document.getElementById('openaiBaseUrl').value.trim(),
            system_persona: document.getElementById('systemPersona').value,
            quick_instructions: collectQuickInstructions(),
            gemini_remark: document.getElementById('geminiRemark').value.trim(),
            deepseek_remark: document.getElementById('deepseekRemark').value.trim(),
            openai_remark: document.getElementById('openaiRemark').value.trim(),
            gemini_socks5: {
                enabled: document.getElementById('geminiSocksEnabled').checked,
                hostname: document.getElementById('geminiSocksHost').value.trim(),
                port: Number(document.getElementById('geminiSocksPort').value || 0),
                username: document.getElementById('geminiSocksUser').value.trim(),
                password: document.getElementById('geminiSocksPass').value,
                keep_password: true,
            },
            cloudflare_account_id: document.getElementById('clefAccountId').value.trim(),
            cloudflare_model: document.getElementById('clefModel').value,
            cloudflare_remark: document.getElementById('clefRemark').value.trim(),
            order_api_base_url: document.getElementById('orderApiBaseUrl').value.trim(),
            ...collectHydrogenSettings(),
            ...collectOpenaiGeneration(),
            ...collectDeepseekGeneration(),
            ...extra,
        };
        const geminiKey = document.getElementById('geminiApiKey').value.trim();
        const deepseekKey = document.getElementById('deepseekApiKey').value.trim();
        const clefToken = document.getElementById('clefApiToken').value.trim();
        if (geminiKey) payload.gemini_api_key = geminiKey;
        if (deepseekKey) payload.deepseek_api_key = deepseekKey;
        const openaiKey = document.getElementById('openaiApiKey').value.trim();
        if (openaiKey) payload.openai_api_key = openaiKey;
        if (clefToken) payload.cloudflare_api_token = clefToken;
        const orderApiKey = document.getElementById('orderApiKey').value.trim();
        if (orderApiKey) payload.order_api_key = orderApiKey;
        await api('/api/ai/settings', { method: 'PUT', body: JSON.stringify(payload) });
        showToast('设置已保存');
        await loadSettings();
    }

    function collectCredentialOverrides() {
        const payload = {
            provider: document.getElementById('aiProvider').value,
            model: document.getElementById('aiModel').value.trim(),
            gemini_base_url: document.getElementById('geminiBaseUrl').value.trim(),
            deepseek_base_url: document.getElementById('deepseekBaseUrl').value.trim(),
            openai_base_url: document.getElementById('openaiBaseUrl').value.trim(),
            gemini_socks5: {
                enabled: document.getElementById('geminiSocksEnabled').checked,
                hostname: document.getElementById('geminiSocksHost').value.trim(),
                port: Number(document.getElementById('geminiSocksPort').value || 0),
                username: document.getElementById('geminiSocksUser').value.trim(),
                password: document.getElementById('geminiSocksPass').value,
                keep_password: true,
            },
        };
        const geminiKey = document.getElementById('geminiApiKey').value.trim();
        const deepseekKey = document.getElementById('deepseekApiKey').value.trim();
        if (geminiKey) payload.gemini_api_key = geminiKey;
        if (deepseekKey) payload.deepseek_api_key = deepseekKey;
        const openaiKey = document.getElementById('openaiApiKey').value.trim();
        if (openaiKey) payload.openai_api_key = openaiKey;
        return payload;
    }

    function collectClefOverrides() {
        const payload = {
            cloudflare_account_id: document.getElementById('clefAccountId').value.trim(),
            cloudflare_model: document.getElementById('clefModel').value,
        };
        const token = document.getElementById('clefApiToken').value.trim();
        if (token) payload.cloudflare_api_token = token;
        return payload;
    }

    function updateModelPresets(models) {
        const datalist = document.getElementById('aiModelPresets');
        if (!datalist) return;
        datalist.innerHTML = '';
        (models || []).forEach((model) => {
            const option = document.createElement('option');
            option.value = model.id || '';
            if (model.display_name && model.display_name !== model.id) {
                option.label = model.display_name;
            }
            datalist.appendChild(option);
        });
    }

    function renderModelList(models, provider) {
        const root = document.getElementById('aiModelList');
        const hint = document.getElementById('aiModelListHint');
        const current = document.getElementById('aiModel').value.trim();
        root.innerHTML = '';
        if (!models || !models.length) {
            root.hidden = true;
            hint.textContent = `当前提供商 ${provider || ''} 未返回可用模型`;
            return;
        }
        root.hidden = false;
        hint.textContent = `已读取 ${models.length} 个模型（${provider}），点击可填入`;
        models.forEach((model) => {
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'model-chip' + (model.id === current ? ' active' : '');
            btn.textContent = model.id;
            btn.title = model.display_name || model.id;
            btn.addEventListener('click', () => {
                document.getElementById('aiModel').value = model.id;
                renderGenerationSettings();
                root.querySelectorAll('.model-chip').forEach((el) => el.classList.remove('active'));
                btn.classList.add('active');
                showToast(`已选择模型：${model.id}`);
            });
            root.appendChild(btn);
        });
        updateModelPresets(models);
    }

    async function fetchAvailableModels() {
        const btn = document.getElementById('fetchModelsBtn');
        const hint = document.getElementById('aiModelListHint');
        const prevLabel = btn.textContent;
        btn.disabled = true;
        btn.textContent = '读取中…';
        hint.textContent = '正在读取当前提供商可用模型…';
        try {
            const data = await api('/api/ai/settings/models', {
                method: 'POST',
                body: JSON.stringify(collectCredentialOverrides()),
            });
            if (data.provider !== document.getElementById('aiProvider').value) return;
            renderModelList(data.models || [], data.provider || '');
            showToast(`已读取 ${data.count || 0} 个模型`);
        } finally {
            btn.disabled = false;
            btn.textContent = prevLabel;
        }
    }

    async function testSettings() {
        const overrides = collectCredentialOverrides();
        if (usesHydrogen()) Object.assign(overrides, collectHydrogenSettings());
        if (overrides.provider === 'openai') Object.assign(overrides, collectOpenaiGeneration());
        if (overrides.provider === 'deepseek') Object.assign(overrides, collectDeepseekGeneration());
        const data = await api('/api/ai/settings/test', {
            method: 'POST',
            body: JSON.stringify(overrides),
        });
        showToast(`连接成功：${data.provider} / ${data.model}`);
    }

    async function testClef() {
        const data = await api('/api/ai/settings/clef-test', {
            method: 'POST',
            body: JSON.stringify(collectClefOverrides()),
        });
        showToast(`Clef 连接成功：${data.model || 'clef-flash'}`);
    }

    async function loadKnowledge() {
        const data = await api('/api/ai/knowledge');
        const root = document.getElementById('knowledgeList');
        root.innerHTML = '';
        (data.entries || []).forEach((entry) => {
            const card = document.createElement('div');
            card.className = 'card';
            card.innerHTML = `
                <h3>${escapeHtml(entry.title)}</h3>
                <div class="meta">${escapeHtml(entry.category)} · priority ${entry.priority} · ${entry.enabled ? '启用' : '停用'}</div>
                <div>${escapeHtml(entry.content)}</div>
                <div class="meta" style="margin-top:8px;">关键词：${escapeHtml((entry.keywords || []).join(', '))}</div>
                <div class="btn-row">
                    <button class="btn" type="button" data-toggle="${entry.id}">${entry.enabled ? '停用' : '启用'}</button>
                    <button class="btn btn-danger" type="button" data-del="${entry.id}">删除</button>
                </div>
            `;
            card.querySelector('[data-toggle]')?.addEventListener('click', async () => {
                await api(`/api/ai/knowledge/${entry.id}`, {
                    method: 'PUT',
                    body: JSON.stringify({ ...entry, enabled: !entry.enabled }),
                });
                await loadKnowledge();
            });
            card.querySelector('[data-del]')?.addEventListener('click', async () => {
                if (!confirm('确认删除该知识条目？')) return;
                await api(`/api/ai/knowledge/${entry.id}`, { method: 'DELETE' });
                await loadKnowledge();
            });
            root.appendChild(card);
        });
    }

    async function addKnowledge() {
        const payload = {
            title: document.getElementById('knowledgeTitle').value.trim(),
            category: document.getElementById('knowledgeCategory').value.trim() || 'general',
            keywords: splitCsv(document.getElementById('knowledgeKeywords').value),
            priority: Number(document.getElementById('knowledgePriority').value || 0),
            content: document.getElementById('knowledgeContent').value.trim(),
            enabled: true,
        };
        await api('/api/ai/knowledge', { method: 'POST', body: JSON.stringify(payload) });
        document.getElementById('knowledgeTitle').value = '';
        document.getElementById('knowledgeContent').value = '';
        document.getElementById('knowledgeKeywords').value = '';
        showToast('知识已新增');
        await loadKnowledge();
    }

    async function loadRules() {
        const data = await api('/api/ai/rules');
        const root = document.getElementById('rulesList');
        root.innerHTML = '';
        (data.rules || []).forEach((rule) => {
            const card = document.createElement('div');
            card.className = 'card';
            card.innerHTML = `
                <h3>${escapeHtml(rule.version_label || ('规则 #' + rule.id))}</h3>
                <div class="meta">
                    <span class="badge ${escapeHtml(rule.risk_level)}">${escapeHtml(rule.risk_level)}</span>
                    ${escapeHtml(rule.status)} · priority ${rule.priority} · ${rule.enabled ? '启用' : '停用'}
                </div>
                <div>${escapeHtml(rule.instruction)}</div>
                <div class="meta" style="margin-top:8px;">关键词：${escapeHtml((rule.keywords || []).join(', '))}</div>
                <div class="meta">禁止短语：${escapeHtml((rule.forbidden_phrases || []).join(', '))}</div>
                <div class="btn-row">
                    ${rule.status !== 'published' ? `<button class="btn btn-primary" type="button" data-publish="${rule.id}">发布</button>` : ''}
                    <button class="btn" type="button" data-archive="${rule.id}">归档</button>
                    <button class="btn btn-danger" type="button" data-del="${rule.id}">删除</button>
                </div>
            `;
            card.querySelector('[data-publish]')?.addEventListener('click', async () => {
                await api(`/api/ai/rules/${rule.id}/publish`, { method: 'POST', body: '{}' });
                await loadRules();
            });
            card.querySelector('[data-archive]')?.addEventListener('click', async () => {
                await api(`/api/ai/rules/${rule.id}`, {
                    method: 'PUT',
                    body: JSON.stringify({ status: 'archived' }),
                });
                await loadRules();
            });
            card.querySelector('[data-del]')?.addEventListener('click', async () => {
                if (!confirm('确认删除该规则？')) return;
                await api(`/api/ai/rules/${rule.id}`, { method: 'DELETE' });
                await loadRules();
            });
            root.appendChild(card);
        });
    }

    function collectRulePayload(status) {
        return {
            version_label: document.getElementById('ruleLabel').value.trim(),
            risk_level: document.getElementById('ruleRisk').value,
            keywords: splitCsv(document.getElementById('ruleKeywords').value),
            intents: splitCsv(document.getElementById('ruleIntents').value),
            forbidden_phrases: splitCsv(document.getElementById('ruleForbidden').value),
            priority: Number(document.getElementById('rulePriority').value || 0),
            instruction: document.getElementById('ruleInstruction').value.trim(),
            status,
            enabled: true,
        };
    }

    async function addRule(status) {
        await api('/api/ai/rules', { method: 'POST', body: JSON.stringify(collectRulePayload(status)) });
        showToast(status === 'published' ? '规则已发布' : '草稿已创建');
        await loadRules();
    }

    async function testRules() {
        const text = document.getElementById('ruleTestText').value.trim();
        const data = await api('/api/ai/rules/test', { method: 'POST', body: JSON.stringify({ text }) });
        document.getElementById('ruleTestResult').textContent = JSON.stringify(data, null, 2);
    }

    async function loadRuns() {
        const data = await api('/api/ai/analysis-runs?limit=50');
        const body = document.getElementById('runsTableBody');
        body.innerHTML = '';
        (data.runs || []).forEach((run) => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${escapeHtml(run.created_at || '')}</td>
                <td>${escapeHtml(run.account_email || '')}</td>
                <td>${escapeHtml(run.context_scope || '')}</td>
                <td>${escapeHtml((run.provider || '') + ' / ' + (run.model || ''))}</td>
                <td>${escapeHtml(run.status || '')}</td>
                <td><span class="badge ${escapeHtml(run.risk_level || '')}">${escapeHtml(run.risk_level || '-')}</span></td>
                <td>${escapeHtml(String(run.duration_ms ?? ''))}ms</td>
                <td>${escapeHtml(run.summary_zh || run.error_message || '')}</td>
            `;
            body.appendChild(tr);
        });
    }

    function escapeHtml(value) {
        return String(value ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function bindEvents() {
        document.getElementById('aiProvider').addEventListener('change', (event) => {
            const model = document.getElementById('aiModel');
            modelByProvider.set(activeProvider, model.value);
            activeProvider = event.target.value;
            model.value = modelByProvider.get(activeProvider) ?? event.target.selectedOptions[0]?.dataset.defaultModel ?? '';
            document.getElementById('aiModelList').hidden = true;
            document.getElementById('aiModelListHint').textContent = '';
            renderGenerationSettings();
        });
        document.getElementById('aiModel').addEventListener('input', renderGenerationSettings);
        for (const [field, config] of Object.entries(openaiEfforts)) {
            document.getElementById(config.id).addEventListener('change', event => {
                openaiEffortPreferences[field] = event.target.value;
            });
        }
        document.getElementById('geminiSocksEnabled').addEventListener('change', renderGeminiProxyStatus);
        document.querySelectorAll('.ai-tab').forEach((btn) => {
            btn.addEventListener('click', () => switchTab(btn.dataset.tab));
        });
        document.getElementById('reloadBillingBtn').addEventListener('click', () => {
            loadBilling().catch(err => showToast(err.message, true));
        });
        document.getElementById('billingRatesForm').addEventListener('submit', (event) => {
            saveBillingRates(event).catch(err => showToast(err.message, true));
        });
        document.getElementById('addQuickInstructionBtn').addEventListener('click', () => {
            appendQuickInstructionRow('');
        });
        document.getElementById('saveSettingsBtn').addEventListener('click', () => {
            saveSettings().catch((err) => showToast(err.message, true));
        });
        document.getElementById('testSettingsBtn').addEventListener('click', () => {
            testSettings().catch((err) => showToast(err.message, true));
        });
        document.getElementById('testClefBtn').addEventListener('click', () => {
            testClef().catch((err) => showToast(err.message, true));
        });
        document.getElementById('fetchModelsBtn').addEventListener('click', () => {
            fetchAvailableModels().catch((err) => showToast(err.message, true));
        });
        document.getElementById('clearGeminiKeyBtn').addEventListener('click', () => {
            saveSettings({ clear_gemini_api_key: true }).catch((err) => showToast(err.message, true));
        });
        document.getElementById('clearDeepseekKeyBtn').addEventListener('click', () => {
            saveSettings({ clear_deepseek_api_key: true }).catch((err) => showToast(err.message, true));
        });
        document.getElementById('clearOpenaiKeyBtn').addEventListener('click', () => {
            saveSettings({ clear_openai_api_key: true }).catch((err) => showToast(err.message, true));
        });
        document.getElementById('clearClefTokenBtn').addEventListener('click', () => {
            saveSettings({ clear_cloudflare_api_token: true }).catch((err) => showToast(err.message, true));
        });
        document.getElementById('clearOrderApiKeyBtn').addEventListener('click', () => {
            saveSettings({ clear_order_api_key: true }).catch((err) => showToast(err.message, true));
        });
        document.getElementById('addKnowledgeBtn').addEventListener('click', () => {
            addKnowledge().catch((err) => showToast(err.message, true));
        });
        document.getElementById('reloadKnowledgeBtn').addEventListener('click', () => {
            loadKnowledge().catch((err) => showToast(err.message, true));
        });
        document.getElementById('addRuleDraftBtn').addEventListener('click', () => {
            addRule('draft').catch((err) => showToast(err.message, true));
        });
        document.getElementById('addRulePublishedBtn').addEventListener('click', () => {
            addRule('published').catch((err) => showToast(err.message, true));
        });
        document.getElementById('testRulesBtn').addEventListener('click', () => {
            testRules().catch((err) => showToast(err.message, true));
        });
        document.getElementById('reloadRulesBtn').addEventListener('click', () => {
            loadRules().catch((err) => showToast(err.message, true));
        });
        document.getElementById('reloadRunsBtn').addEventListener('click', () => {
            loadRuns().catch((err) => showToast(err.message, true));
        });
    }

    async function boot() {
        bindEvents();
        try {
            await ensureCsrf();
            await loadSettings();
            await loadKnowledge();
            await loadRules();
            await loadRuns();
        } catch (err) {
            showToast(err.message || '加载失败', true);
        }
    }

    document.addEventListener('DOMContentLoaded', boot);
})();
