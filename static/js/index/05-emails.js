        /* global AGGREGATED_INBOX_ACCOUNT_KEY, EMAIL_DETAIL_REQUEST_TIMEOUT_MS, EMAIL_LIST_REQUEST_TIMEOUT_MS, MailPrivacy, accountsCache, adjustAccountUnreadCount, adjustIframeHeight, aggregatedInboxGroupId, applyAccountUnreadCountsMap, applyEmailListCache, closeMobilePanels, closeNavbarActionsMenu, copyCurrentEmail, currentAccount, currentEmailDetail, currentEmailId, currentEmails, currentFolder, currentGroupId, currentMethod, currentSkip, emailListCache, escapeHtml, fetchWithTimeout, formatDate, getAggregatedInboxCacheAccountKey, getCanonicalMailFolder, getEmailListCacheEntry, getFolderDisplayName, getNextEmailSkipFromCache, handleApiError, hasMoreEmails, hideModal, invalidateEmailListCache, isAggregatedInboxMode, isNormalMailLocalRetentionEnabled, isTempEmailGroup, isTimeoutAbortError, loadCloudflareGlobalMessages, mergeFolderSummaries, normalizeFolderSummaries, renderCloudflareGlobalFilterBar, renderColoredRemarkMarkup, renderEmptyStateMarkup, scheduleEmailListLoadCheck, shouldHydrateEmailListFromLocalRetention, showEmailFetchErrorModal, showMobileEmailDetail, showModal, showToast, statusFilterOverrideEmails, updateMobileContext, updateModalBodyState */

        // ==================== 邮件相关 ====================

        function invalidateTrustedJunkMoveCaches(data, accountEmail, groupId) {
            if (typeof invalidateEmailListCache !== 'function') return;
            if (data.trusted_junk_moved) invalidateEmailListCache(accountEmail, 'all');
            const movedAccounts = (data.account_summaries || []).filter(summary => summary.trusted_junk_moved);
            if (movedAccounts.length) {
                for (const summary of movedAccounts) invalidateEmailListCache(summary.account_email, 'all');
                invalidateEmailListCache(getAggregatedInboxCacheAccountKey(groupId), 'all');
            }
        }

        function syncCachesAfterAggregatedFetch(data, options = {}) {
            if (!data || data.success !== true) {
                return;
            }

            const folder = String(options.folder || currentFolder || 'all').trim().toLowerCase() || 'all';

            // 聚合（本地或远程）刷新后失效各账号列表缓存，避免点进单账号仍读旧的 Graph/IMAP 快照
            if (Array.isArray(data.account_summaries)) {
                data.account_summaries.forEach(summary => {
                    if (!summary || summary.success === false) {
                        return;
                    }
                    const accountEmail = String(summary.account_email || '').trim();
                    if (accountEmail && typeof invalidateEmailListCache === 'function') {
                        invalidateEmailListCache(accountEmail, folder);
                    }
                });
            }

            if (typeof applyAccountUnreadCountsMap === 'function' && !inboxDiscoveryEventSource) {
                applyAccountUnreadCountsMap(data.unread_by_account, {
                    aggregatedTotal: data.unread_total
                });
            }
        }

        function isNormalMailboxListRequest() {
            return !isTempEmailGroup && currentMethod !== 'cloudflare-admin' && !isAggregatedInboxMode();
        }

        function getEmailAccountAddress(emailItem = {}) {
            return String(emailItem?.account_email || emailItem?.accountEmail || '').trim();
        }

        function getEmailSelectionKey(emailItem, fallbackFolder = currentFolder) {
            const stableKey = getEmailMessageStableKey(emailItem, fallbackFolder);
            if (!stableKey) {
                return '';
            }
            const accountId = emailItem?.account_id != null && emailItem?.account_id !== ''
                ? String(emailItem.account_id)
                : '';
            const accountEmail = getEmailAccountAddress(emailItem).toLowerCase();
            const accountPart = accountId || accountEmail || (isAggregatedInboxMode() ? '' : String(currentAccount || ''));
            return accountPart ? `${accountPart}::${stableKey}` : stableKey;
        }

        const backgroundMailboxSyncs = new Map();
        const pendingNewMailSyncs = new Map();
        const BACKGROUND_MAIL_ERROR_MODAL_COOLDOWN_MS = 5 * 60 * 1000;
        let lastBackgroundMailErrorModal = { key: '', shownAt: 0 };
        const normalDetailIframeResizeResources = { timers: [], observer: null };
        const fullscreenIframeResizeResources = { timers: [], observer: null };
        const NEW_EMAIL_HIGHLIGHT_CLEAR_DELAY_MS = 3500;

        function cleanupIframeResizeResources(resources) {
            (resources.timers || []).forEach(timerId => window.clearTimeout(timerId));
            resources.timers = [];
            if (resources.observer) {
                resources.observer.disconnect();
                resources.observer = null;
            }
        }

        function cleanupNormalDetailIframeResizeResources() {
            cleanupIframeResizeResources(normalDetailIframeResizeResources);
        }

        function cleanupFullscreenIframeResizeResources() {
            cleanupIframeResizeResources(fullscreenIframeResizeResources);
        }

        function getNormalMailboxRemoteMethod() {
            const cacheAccountKey = isAggregatedInboxMode()
                ? getAggregatedInboxCacheAccountKey()
                : currentAccount;
            const cacheMethod = getEmailListCacheEntry(cacheAccountKey, currentFolder)?.remote_method;
            return cacheMethod || currentMethod;
        }

        function getRemoteMailboxMethodFallback() {
            const method = String(getNormalMailboxRemoteMethod() || '').trim().toLowerCase();
            return ['graph', 'imap'].includes(method) ? method : 'graph';
        }

        function resolveMailboxAccountMeta(emailItem = {}) {
            const fromItem = {
                account_type: emailItem?.account_type || emailItem?.accountType || '',
                provider: emailItem?.provider || ''
            };
            if (fromItem.account_type || fromItem.provider) {
                return fromItem;
            }
            const email = String(
                getEmailAccountAddress(emailItem) || (!isAggregatedInboxMode() ? currentAccount : '')
            ).trim().toLowerCase();
            if (!email || typeof accountsCache !== 'object' || !accountsCache) {
                return fromItem;
            }
            for (const value of Object.values(accountsCache)) {
                const accounts = Array.isArray(value) ? value : [];
                const found = accounts.find(account => String(account?.email || '').trim().toLowerCase() === email);
                if (found) {
                    return {
                        account_type: found.account_type || '',
                        provider: found.provider || ''
                    };
                }
            }
            return fromItem;
        }

        function isMicrosoftMailboxAccount(emailItem = {}) {
            const meta = resolveMailboxAccountMeta(emailItem);
            const accountType = String(meta.account_type || '').trim().toLowerCase();
            const provider = String(meta.provider || '').trim().toLowerCase();
            if (accountType === 'imap') {
                return false;
            }
            return accountType === 'outlook'
                || ['outlook', 'microsoft', 'hotmail', 'live'].includes(provider)
                || (!accountType && !provider);
        }

        function getCurrentEmailRemoteActionMethod(emailItem = {}) {
            if (isMicrosoftMailboxAccount(emailItem)) {
                return 'graph';
            }
            const idMode = String(emailItem?.id_mode || emailItem?.idMode || '').trim().toLowerCase();
            if (idMode === 'graph') {
                return 'graph';
            }
            return 'imap';
        }

        function buildEmailListRequestUrl(email, params = {}) {
            const query = typeof buildMailFolderListParams === 'function'
                ? buildMailFolderListParams(params)
                : new URLSearchParams(params);
            return `/api/emails/${encodeURIComponent(email)}?${query.toString()}`;
        }

        function setEmailListLoadingState(isLoading, options = {}) {
            const refreshBtn = document.querySelector('.refresh-btn');
            const folderTabs = document.querySelectorAll('.folder-tab');
            const isBackgroundSync = options.background === true;

            if (refreshBtn) {
                refreshBtn.disabled = isLoading && !isBackgroundSync;
                refreshBtn.classList.toggle('spinning', isLoading);
                refreshBtn.title = isLoading
                    ? (isBackgroundSync ? '本地保留邮件已显示，正在后台同步远程邮件' : '正在获取邮件...')
                    : `获取最近 ${getEmailFetchTop()} 封`;
                refreshBtn.toggleAttribute('aria-busy', isLoading);
            }
            const fetchTopInput = document.getElementById('emailFetchTopInput');
            if (fetchTopInput) {
                fetchTopInput.disabled = isLoading && !isBackgroundSync;
            }
            folderTabs.forEach(tab => {
                tab.disabled = isLoading && !isBackgroundSync;
                tab.title = isLoading && isBackgroundSync
                    ? '本地保留邮件已显示，后台同步进行中'
                    : '';
            });
        }

        function isCurrentMailboxContext(context) {
            if (!context) {
                return false;
            }
            if (context.viewSeq !== undefined && context.viewSeq !== mailboxViewSeq) return false;
            const contextFolder = String(context.folder || '').trim() || 'all';
            const currentViewFolder = String(currentFolder || '').trim() || 'all';
            if (contextFolder !== currentViewFolder) {
                return false;
            }
            if (context.aggregated === true || context.account === AGGREGATED_INBOX_ACCOUNT_KEY) {
                return isAggregatedInboxMode();
            }
            return !isAggregatedInboxMode() && currentAccount === context.account;
        }

        function getCurrentMailboxContext() {
            return {
                account: isAggregatedInboxMode() ? AGGREGATED_INBOX_ACCOUNT_KEY : currentAccount,
                folder: currentFolder,
                aggregated: isAggregatedInboxMode()
            };
        }

        function beginMailboxViewChange() {
            mailboxViewSeq += 1;
            isFetchingRecentEmails = false;
            // Cached views may return without loading; release the previous view's controls now.
            setEmailListLoadingState(false);
            currentEmailTotalCount = 0;
            if (typeof clearKeywordSearchResults === 'function') {
                keywordSearchSeq += 1;
                clearKeywordSearchResults();
            }
            if (typeof setMailSyncStatus === 'function') {
                setMailSyncStatus('');
            }
        }

        function coerceMailReadState(value) {
            if (value === false || value === 0 || value === '0') {
                return false;
            }
            if (typeof value === 'string') {
                const normalized = value.trim().toLowerCase();
                if (['false', 'no', 'off', 'unread', ''].includes(normalized)) {
                    return false;
                }
                if (['true', 'yes', 'on', '1', 'read'].includes(normalized)) {
                    return true;
                }
                return false;
            }
            if (value == null) {
                return null;
            }
            return Boolean(value);
        }

        function isSelfCopyEmail(email) {
            if (!email || typeof email !== 'object') {
                return false;
            }
            const value = email.is_self_copy;
            return value === true || value === 1 || value === '1';
        }

        function renderSelfCopyBadge() {
            return '<span class="email-self-copy-badge" title="发给自己的回复副本，已读且不转发">自发副本</span>';
        }

        function isShopifyOrderEmail(email) {
            if (!email || typeof email !== 'object') {
                return false;
            }
            const value = email.is_shopify_order;
            if (value === true || value === 1 || value === '1') {
                return true;
            }
            return typeof value === 'string' && ['true', 'yes', 'on'].includes(value.trim().toLowerCase());
        }

        function renderShopifyOrderBadge() {
            return '<span class="email-shopify-order-badge" title="Shopify 订单邮件" aria-label="Shopify 订单邮件">Shopify 订单</span>';
        }

        function renderShopifyOrderSummary(email) {
            const order = email.shopify_order;
            if (!isShopifyOrderEmail(email) || !order) return '';
            const items = order.items.map(item => `<li>${escapeHtml(item)}</li>`).join('');
            return `
                <dl class="shopify-order-summary">
                    <dt>订单金额</dt>
                    <dd><strong>${escapeHtml(order.total || '未提取')}</strong></dd>
                    <dt>订单明细</dt>
                    <dd>${items ? `<ul>${items}</ul>` : '未提取'}</dd>
                    <dt>收货地址</dt>
                    <dd>${escapeHtml(order.address || '未提取')}</dd>
                </dl>`;
        }

        function isEmailUnread(email) {
            if (!email || typeof email !== 'object') {
                return false;
            }
            const raw = Object.prototype.hasOwnProperty.call(email, 'is_read')
                ? email.is_read
                : email.isRead;
            return coerceMailReadState(raw) === false;
        }

        function coerceMailFlagState(value) {
            if (value && typeof value === 'object') {
                const status = String(value.flagStatus || value.flag_status || '').trim().toLowerCase();
                return status === 'flagged';
            }
            if (value === true || value === 1 || value === '1') {
                return true;
            }
            if (typeof value === 'string') {
                const normalized = value.trim().toLowerCase();
                return ['true', 'yes', 'on', 'flagged', 'flag'].includes(normalized);
            }
            return false;
        }

        function isEmailFlagged(email) {
            if (!email || typeof email !== 'object') {
                return false;
            }
            if (Object.prototype.hasOwnProperty.call(email, 'is_flagged')) {
                return coerceMailFlagState(email.is_flagged);
            }
            if (Object.prototype.hasOwnProperty.call(email, 'isFlagged')) {
                return coerceMailFlagState(email.isFlagged);
            }
            if (email.flag != null) {
                return coerceMailFlagState(email.flag);
            }
            return false;
        }

        function normalizeEmailListItems(emails) {
            return (Array.isArray(emails) ? emails : []).map(email => {
                if (!email || typeof email !== 'object') {
                    return email;
                }
                const rawRead = Object.prototype.hasOwnProperty.call(email, 'is_read')
                    ? email.is_read
                    : email.isRead;
                if (rawRead !== undefined) {
                    email.is_read = coerceMailReadState(rawRead) === true;
                }
                const rawFlag = Object.prototype.hasOwnProperty.call(email, 'is_flagged')
                    ? email.is_flagged
                    : (Object.prototype.hasOwnProperty.call(email, 'isFlagged')
                        ? email.isFlagged
                        : email.flag);
                if (rawFlag !== undefined) {
                    email.is_flagged = coerceMailFlagState(rawFlag);
                }
                return email;
            });
        }

        let statusFilterOverrideEmails = null;
        let statusFilterHydrateSeq = 0;
        const openedUnreadEmailKeys = new Set();

        function clearEmailStatusFilterOverride() {
            statusFilterOverrideEmails = null;
            openedUnreadEmailKeys.clear();
        }

        function staysInUnreadEmailList(email) {
            return isEmailUnread(email) || openedUnreadEmailKeys.has(getEmailSelectionKey(email));
        }

        let currentEmailKeyword = '';
        let keywordSearchEmails = null;
        let keywordSearchSeq = 0;
        let keywordSearchHasMore = false;
        let keywordSearchNextSkip = 0;
        let keywordSearchTotal = 0;
        let keywordSearchLoading = false;
        const EMAIL_KEYWORD_SEARCH_PAGE_SIZE = 50;
        let currentEmailTotalCount = 0;
        const EMAIL_FETCH_PAGE_SIZE = 50;
        const EMAIL_FETCH_TOP_DEFAULT = 50;
        const EMAIL_FETCH_TOP_MIN = 1;
        const EMAIL_FETCH_TOP_MAX = 2000;
        const EMAIL_FETCH_TOP_STORAGE_KEY = 'emailFetchRecentTop';
        let isFetchingRecentEmails = false;
        let mailboxViewSeq = 0;

        function getEmailSearchKeyword() {
            return String(currentEmailKeyword || '').trim().toLowerCase();
        }

        function isMailboxKeywordSearchActive() {
            return Boolean(getEmailSearchKeyword()) && Array.isArray(keywordSearchEmails);
        }

        function keywordSearchHasMoreResults() {
            return isMailboxKeywordSearchActive() && keywordSearchHasMore === true;
        }

        function clearKeywordSearchResults() {
            keywordSearchEmails = null;
            keywordSearchHasMore = false;
            keywordSearchNextSkip = 0;
            keywordSearchTotal = 0;
            keywordSearchLoading = false;
        }

        function getRenderedEmailListSource(emails = currentEmails) {
            if (isMailboxKeywordSearchActive()) {
                return keywordSearchEmails;
            }
            if (Array.isArray(statusFilterOverrideEmails)) {
                return statusFilterOverrideEmails;
            }
            return emails;
        }

        function stripEmailSearchText(value) {
            return String(value || '')
                .replace(/<[^>]+>/g, ' ')
                .replace(/&nbsp;/gi, ' ')
                .replace(/\s+/g, ' ')
                .trim()
                .toLowerCase();
        }

        function emailMatchesKeyword(email, keyword = getEmailSearchKeyword()) {
            const needle = String(keyword || '').trim().toLowerCase();
            if (!needle) {
                return true;
            }
            if (email?.keyword_hit === true) {
                return true;
            }
            const haystack = [
                email?.subject,
                email?.from,
                email?.to,
                email?.body_preview,
                email?.body,
                email?.note,
                email?.contact_note,
                email?.contact_email,
                email?.account_email,
                email?.accountEmail
            ].map(stripEmailSearchText).join('\n');
            return haystack.includes(needle);
        }

        function resolveEmailListKeyword(options = {}) {
            if (Object.prototype.hasOwnProperty.call(options, 'keyword')) {
                return String(options.keyword || '').trim();
            }
            return getEmailSearchKeyword();
        }

        function findEmailForListAction(messageId, index) {
            const id = String(messageId || '').trim();
            const lists = [];
            if (Array.isArray(keywordSearchEmails) && keywordSearchEmails.length) {
                lists.push(keywordSearchEmails);
            }
            if (Array.isArray(statusFilterOverrideEmails) && statusFilterOverrideEmails.length) {
                lists.push(statusFilterOverrideEmails);
            }
            if (Array.isArray(currentEmails) && currentEmails.length) {
                lists.push(currentEmails);
            }
            if (id) {
                for (const list of lists) {
                    const found = list.find(email => (
                        String(email?.id || '') === id
                        || getEmailSelectionKey(email) === id
                    ));
                    if (found) {
                        return found;
                    }
                }
            }
            const indexSource = isMailboxKeywordSearchActive() ? keywordSearchEmails : currentEmails;
            if (Number.isInteger(index) && index >= 0 && indexSource[index]) {
                const fallback = indexSource[index];
                if (!id || String(fallback.id || '') === id) {
                    return fallback;
                }
            }
            return null;
        }

        function getVisibleEmailsForCurrentFilter(emails = currentEmails) {
            const baseEmails = isMailboxKeywordSearchActive() && emails === currentEmails
                ? keywordSearchEmails
                : emails;
            let list = normalizeEmailListItems(Array.isArray(baseEmails) ? baseEmails : []);
            const filter = String(currentEmailStatusFilter || 'all').trim().toLowerCase();
            if (filter === 'unread') {
                list = list.filter(staysInUnreadEmailList);
            } else if (filter === 'read') {
                list = list.filter(email => !isEmailUnread(email));
            } else if (filter === 'flagged') {
                list = list.filter(email => isEmailFlagged(email));
            }
            const keyword = getEmailSearchKeyword();
            if (keyword) {
                list = list.filter(email => emailMatchesKeyword(email, keyword));
            }
            return list;
        }

        async function hydrateEmailStatusFilterIfNeeded() {
            const filter = String(currentEmailStatusFilter || 'all').trim().toLowerCase();
            if (filter === 'all' || isTempEmailGroup || currentMethod === 'cloudflare-admin') {
                statusFilterOverrideEmails = null;
                return false;
            }
            if (getVisibleEmailsForCurrentFilter(currentEmails).length > 0) {
                statusFilterOverrideEmails = null;
                return false;
            }
            if (typeof isNormalMailLocalRetentionEnabled !== 'function' || !isNormalMailLocalRetentionEnabled()) {
                return false;
            }
            if (!isAggregatedInboxMode() && !currentAccount) {
                return false;
            }

            const seq = ++statusFilterHydrateSeq;
            const account = currentAccount;
            const folder = currentFolder;
            try {
                const url = isAggregatedInboxMode()
                    ? buildAggregatedEmailsUrl({
                        source: 'local',
                        folder,
                        skip: 0,
                        top: 100,
                        status: filter,
                        keyword: getEmailSearchKeyword()
                    })
                    : buildEmailListRequestUrl(account, {
                        source: 'local',
                        folder,
                        skip: 0,
                        top: 100,
                        status: filter,
                        keyword: getEmailSearchKeyword()
                    });
                const response = await fetchWithTimeout(url, {
                    timeoutMs: EMAIL_LIST_REQUEST_TIMEOUT_MS,
                    timeoutMessage: '读取本地筛选邮件超时'
                });
                const data = await response.json();
                if (seq !== statusFilterHydrateSeq) {
                    return false;
                }
                if (
                    currentEmailStatusFilter !== filter
                    || currentAccount !== account
                    || currentFolder !== folder
                ) {
                    return false;
                }
                const emails = normalizeEmailListItems(data.emails);
                if (!data.success || !emails.length) {
                    return false;
                }
                statusFilterOverrideEmails = emails;
                renderEmailList(currentEmails);
                return true;
            } catch (error) {
                return false;
            }
        }

        function setEmailTotalCount(value, options = {}) {
            const total = Number(value);
            if (!Number.isFinite(total) || total < 0) {
                return currentEmailTotalCount;
            }
            currentEmailTotalCount = options.merge === false
                ? total
                : Math.max(currentEmailTotalCount || 0, total);
            return currentEmailTotalCount;
        }

        function rememberEmailTotalFromPayload(payload) {
            if (!payload || typeof payload !== 'object') {
                return currentEmailTotalCount;
            }
            if (!Object.prototype.hasOwnProperty.call(payload, 'count')) {
                return currentEmailTotalCount;
            }
            return setEmailTotalCount(payload.count, { merge: true });
        }

        function getDisplayedEmailCount() {
            const source = getRenderedEmailListSource(currentEmails);
            if (isTempEmailGroup || currentMethod === 'cloudflare-admin') {
                return Array.isArray(source) ? source.length : 0;
            }
            if (typeof getVisibleEmailsForCurrentFilter === 'function') {
                return getVisibleEmailsForCurrentFilter(source).length;
            }
            return Array.isArray(source) ? source.length : 0;
        }

        function getEmailListTotalCount(listedCount = 0) {
            const loadedCount = Array.isArray(currentEmails) ? currentEmails.length : 0;
            return Math.max(currentEmailTotalCount || 0, loadedCount, Number(listedCount) || 0);
        }

        function updateEmailCountDisplay(options = {}) {
            const emailCountEl = document.getElementById('emailCount');
            if (!emailCountEl) {
                return;
            }
            if (options.clear === true) {
                currentEmailTotalCount = 0;
                emailCountEl.textContent = '';
                emailCountEl.removeAttribute('title');
                return;
            }
            if (isMailboxKeywordSearchActive()) {
                const listed = getDisplayedEmailCount();
                const total = Math.max(Number(keywordSearchTotal) || 0, listed);
                emailCountEl.textContent = `(${listed}/${total})`;
                emailCountEl.title = `搜索结果 ${listed} 封，共 ${total} 封`;
                return;
            }
            if (Object.prototype.hasOwnProperty.call(options, 'total')) {
                setEmailTotalCount(options.total, { merge: options.merge !== false });
            }
            const listed = getDisplayedEmailCount();
            const total = getEmailListTotalCount(listed);
            emailCountEl.textContent = `(${listed}/${total})`;
            emailCountEl.title = `当前列表 ${listed} 封，共 ${total} 封`;
        }

        function updateEmailListHeader(methodLabel) {
            const methodTag = document.getElementById('methodTag');
            if (methodTag) {
                methodTag.textContent = methodLabel;
                methodTag.style.display = 'inline';
            }
            updateEmailCountDisplay();
        }

        function setMailSyncStatus(message = '') {
            const status = document.getElementById('mailSyncStatus');
            if (!status) {
                return;
            }

            status.textContent = message;
            status.hidden = !message;
        }

        function getEmailListMethodMetadata(data, options = {}) {
            const requestMethod = String(data.request_method || '').trim().toLowerCase();
            const optionMethod = String(options.method || '').trim().toLowerCase();
            let method = requestMethod || optionMethod;
            if (!method) {
                if (options.aggregated === true || String(data.method || '').toLowerCase().includes('aggregated')) {
                    method = 'aggregated';
                } else if (data.method === 'Graph API') {
                    method = 'graph';
                } else {
                    method = 'imap';
                }
            }
            return {
                method,
                remoteMethod: method === 'local' || method === 'aggregated'
                    ? getRemoteMailboxMethodFallback()
                    : method,
                methodLabel: options.methodLabel || data.method || method,
                disableLoadMore: options.disableLoadMore === true
            };
        }

        function getEmailMessageStableKey(emailItem, fallbackFolder = currentFolder) {
            const id = String(emailItem?.id || '').trim();
            if (!id) {
                return '';
            }

            const idMode = String(emailItem?.id_mode || emailItem?.idMode || '').trim().toLowerCase();
            const viewFolder = String(fallbackFolder || currentFolder || '').trim().toLowerCase();
            if (viewFolder === 'all') {
                return `${idMode}::${id}`;
            }
            const folder = typeof getCanonicalMailFolder === 'function'
                ? getCanonicalMailFolder(emailItem?.folder || fallbackFolder)
                : String(emailItem?.folder || fallbackFolder || '').trim();
            return `${String(folder || '').trim().toLowerCase()}::${idMode}::${id}`;
        }

        function buildAggregatedEmailsUrl({ skip = 0, top = 20, folder = currentFolder, source = '', status = '', keyword = '', groupId } = {}) {
            const safeFolder = ['all', 'inbox', 'junkemail'].includes(String(folder || '').toLowerCase())
                ? String(folder || 'all')
                : 'all';
            const query = new URLSearchParams({
                group_id: String(groupId ?? (aggregatedInboxGroupId || currentGroupId || '')),
                folder: safeFolder,
                skip: String(Math.max(0, Number(skip) || 0)),
                top: String(Math.max(0, Number(top) || 20))
            });
            if (source) {
                query.set('source', String(source));
            }
            const statusName = String(status || '').trim().toLowerCase();
            if (statusName && statusName !== 'all') {
                query.set('status', statusName);
            }
            const keywordValue = String(keyword || '').trim();
            if (keywordValue) {
                query.set('keyword', keywordValue);
            }
            return `/api/emails/aggregated?${query.toString()}`;
        }

        function buildAggregatedFetchErrorDetails(data) {
            const details = {};
            const accountErrors = Array.isArray(data?.account_errors) ? data.account_errors : [];
            accountErrors.forEach((item, index) => {
                const key = String(item?.account_email || item?.account_id || `account_${index + 1}`);
                details[key] = item?.error || item || '获取邮件失败';
            });
            if (data?.error) {
                details.error = data.error;
            }
            if (!Object.keys(details).length && data?.details) {
                return data.details;
            }
            return details;
        }

        function getEmailListTimestamp(emailItem) {
            const timestamp = Date.parse(emailItem?.date || emailItem?.received_at || '');
            return Number.isNaN(timestamp) ? 0 : timestamp;
        }

        function mergeEmailListByStableKey(existingEmails, incomingEmails, fallbackFolder = currentFolder) {
            const mergedEmails = [];
            const indexByKey = new Map();
            const newEmails = [];

            (existingEmails || []).forEach(emailItem => {
                const key = getEmailMessageStableKey(emailItem, fallbackFolder);
                if (key) {
                    indexByKey.set(key, mergedEmails.length);
                }
                mergedEmails.push(emailItem);
            });

            (incomingEmails || []).forEach(emailItem => {
                const key = getEmailMessageStableKey(emailItem, fallbackFolder);
                if (key && indexByKey.has(key)) {
                    const index = indexByKey.get(key);
                    mergedEmails[index] = { ...mergedEmails[index], ...emailItem };
                    return;
                }

                if (key) {
                    indexByKey.set(key, mergedEmails.length);
                }
                mergedEmails.push(emailItem);
                newEmails.push(emailItem);
            });

            mergedEmails.sort((left, right) => getEmailListTimestamp(right) - getEmailListTimestamp(left));
            return { emails: mergedEmails, newEmails };
        }

        function cacheEmailListResponse(cacheKey, data, method, methodLabel, options = {}) {
            const emails = Array.isArray(data.emails) ? data.emails : [];
            const disableLoadMore = options.disableLoadMore === true;
            const folderSummaries = options.folderSummaries || data.folder_summaries;
            const requestSkip = Number(options.requestSkip);
            const requestTop = Number(options.requestTop);
            const nextSkip = options.aggregated === true
                ? (Number.isFinite(requestSkip) ? requestSkip : 0) + (Number.isFinite(requestTop) ? requestTop : 20)
                : emails.length;
            emailListCache[cacheKey] = {
                emails,
                has_more: disableLoadMore ? false : data.has_more === true,
                skip: nextSkip,
                method,
                method_label: methodLabel,
                derived_from: null,
                local_retention: data.local_retention === true,
                local_retention_count: Number(data.count) || emails.length,
                folder_summaries: currentFolder === 'all'
                    ? normalizeFolderSummaries(folderSummaries)
                    : undefined
            };
            rememberEmailTotalFromPayload(data);

            if (options.remoteMethod) {
                emailListCache[cacheKey].remote_method = options.remoteMethod;
            }
        }

        function applyEmailListResponse(cacheKey, data, options = {}) {
            const emails = normalizeEmailListItems(data.emails);
            const { method, remoteMethod, methodLabel, disableLoadMore } = getEmailListMethodMetadata(data, options);

            currentEmails = emails;
            currentMethod = method;
            hasMoreEmails = disableLoadMore ? false : data.has_more === true;
            if (options.aggregated === true) {
                const requestSkip = Number(options.requestSkip);
                const requestTop = Number(options.requestTop);
                currentSkip = (Number.isFinite(requestSkip) ? requestSkip : 0)
                    + (Number.isFinite(requestTop) ? requestTop : 20);
            } else {
                currentSkip = currentEmails.length;
            }

            cacheEmailListResponse(cacheKey, data, method, methodLabel, {
                disableLoadMore,
                remoteMethod,
                aggregated: options.aggregated === true,
                requestSkip: options.requestSkip,
                requestTop: options.requestTop
            });
            updateEmailListHeader(methodLabel, currentEmails.length);
            renderEmailList(currentEmails);
            scheduleEmailListLoadCheck(80);
        }

        function getPendingNewMailSyncKey(account = currentAccount, folder = currentFolder) {
            return `${account || ''}_${folder || 'all'}`;
        }

        function hasPendingNewMailSync(account = currentAccount, folder = currentFolder) {
            return pendingNewMailSyncs.has(getPendingNewMailSyncKey(account, folder));
        }

        function updateEmailListCacheRemoteMetadata(cacheKey, data, options = {}) {
            const existingCache = emailListCache[cacheKey];
            if (!existingCache) {
                return;
            }

            const { method, remoteMethod } = getEmailListMethodMetadata(data, options);
            existingCache.remote_method = remoteMethod || method;
            if (currentFolder === 'all' && data.folder_summaries) {
                existingCache.folder_summaries = mergeFolderSummaries(
                    existingCache.folder_summaries,
                    data.folder_summaries
                );
            }
        }

        function queuePendingNewMailSync(syncKey, cacheKey, data, options = {}) {
            const existingEmails = Array.isArray(currentEmails) ? currentEmails : [];
            const incomingEmails = Array.isArray(data.emails) ? data.emails : [];
            const mergedResult = mergeEmailListByStableKey(existingEmails, incomingEmails, options.folder);
            const newlySyncedRows = collectNewlySyncedEmailRows(data, mergedResult, options.folder);

            updateEmailListCacheRemoteMetadata(cacheKey, data, options);
            pendingNewMailSyncs.set(syncKey, {
                cacheKey,
                data,
                options: { ...options },
                newlySyncedRows
            });
            announceNewlySyncedEmailRows(data, newlySyncedRows, options.folder, syncKey);
            return mergedResult;
        }

        let inboxDiscoveryEventSource = null;

        function shouldAcceptInboxDiscoveryEvent(event = {}) {
            if (isTempEmailGroup || !currentAccount) {
                return false;
            }
            const accountEmail = String(event.account_email || '').trim().toLowerCase();
            if (!accountEmail) {
                return false;
            }
            const eventFolder = String(event.folder || 'inbox').trim().toLowerCase() || 'inbox';
            const viewFolder = String(currentFolder || '').toLowerCase();
            if (viewFolder === 'deleteditems') {
                return false;
            }
            if (viewFolder === 'junkemail' && eventFolder !== 'junkemail') {
                return false;
            }
            if (viewFolder === 'inbox' && eventFolder !== 'inbox') {
                return false;
            }
            if (isAggregatedInboxMode()) {
                return true;
            }
            return accountEmail === String(currentAccount || '').trim().toLowerCase();
        }

        function handleInboxDiscoveryNewMailEvent(event = {}) {
            if (!shouldAcceptInboxDiscoveryEvent(event)) {
                return;
            }
            const newCount = Number(event.new_count || 0);
            const emails = Array.isArray(event.emails) ? event.emails : [];
            if (newCount <= 0 || !emails.length) {
                return;
            }

            const accountEmail = String(event.account_email || '').trim();
            const folder = String(event.folder || currentFolder || 'inbox').toLowerCase() || 'inbox';
            if (
                accountEmail
                && typeof invalidateEmailListCache === 'function'
                && String(currentAccount || '').trim().toLowerCase() !== accountEmail.toLowerCase()
            ) {
                invalidateEmailListCache(accountEmail, 'all');
                invalidateEmailListCache(accountEmail, folder);
            }
            const viewAccount = isAggregatedInboxMode()
                ? getAggregatedInboxCacheAccountKey()
                : currentAccount;
            const syncKey = getPendingNewMailSyncKey(viewAccount, currentFolder || 'all');
            const cacheKey = `${viewAccount}_${currentFolder || 'all'}`;
            const payload = {
                success: true,
                emails,
                new_count: newCount,
                new_message_ids: event.new_message_ids || [],
                has_more: hasMoreEmails === true,
                method: isAggregatedInboxMode() ? 'aggregated' : (currentMethod || 'local'),
                request_method: isAggregatedInboxMode() ? 'aggregated' : 'local',
                local_retention: true,
            };

            queuePendingNewMailSync(syncKey, cacheKey, payload, {
                folder: currentFolder || folder,
                context: {
                    account: viewAccount,
                    folder: currentFolder || 'all',
                    account_email: accountEmail,
                },
                announceNewRows: true,
                aggregated: isAggregatedInboxMode(),
            });
        }

        function stopInboxDiscoveryEventSource() {
            if (inboxDiscoveryEventSource) {
                try {
                    inboxDiscoveryEventSource.close();
                } catch (error) {
                    // ignore close errors
                }
                inboxDiscoveryEventSource = null;
            }
        }

        function startInboxDiscoveryEventSource() {
            if (typeof EventSource === 'undefined') {
                return;
            }
            if (!isNormalMailLocalRetentionEnabled()) {
                stopInboxDiscoveryEventSource();
                return;
            }
            if (inboxDiscoveryEventSource) {
                return;
            }

            const source = new EventSource('/api/emails/inbox-discovery/events');
            inboxDiscoveryEventSource = source;
            source.onmessage = (messageEvent) => {
                let payload = null;
                try {
                    payload = JSON.parse(messageEvent.data || '{}');
                } catch (error) {
                    return;
                }
                if (!payload || typeof payload !== 'object') {
                    return;
                }
                if (payload.type === 'new_mail') {
                    handleInboxDiscoveryNewMailEvent(payload);
                } else if (payload.type === 'unread_counts') {
                    applyLiveAccountUnreadCounts(payload);
                }
            };
            source.onerror = () => {
                // 浏览器会自动重连；保留引用即可
            };
        }

        function syncInboxDiscoveryEventSource() {
            if (isNormalMailLocalRetentionEnabled()) {
                startInboxDiscoveryEventSource();
            } else {
                stopInboxDiscoveryEventSource();
                clearLiveAccountUnreadCounts();
            }
        }


        function applyPendingNewMailSync(syncKey = getPendingNewMailSyncKey()) {
            const pending = pendingNewMailSyncs.get(syncKey);
            if (!pending) {
                hideNewMailNotice();
                return false;
            }

            const listElement = document.getElementById('emailList');
            const previousScrollTop = listElement ? listElement.scrollTop : null;
            const mergeResult = mergeEmailListByStableKey(
                Array.isArray(currentEmails) ? currentEmails : [],
                pending.data.emails,
                pending.options.folder
            );
            const newlySyncedRows = collectNewlySyncedEmailRows(
                pending.data,
                mergeResult,
                pending.options.folder
            );
            const { method, remoteMethod, methodLabel } = getEmailListMethodMetadata(
                pending.data,
                pending.options
            );
            markNewlySyncedEmailRows(newlySyncedRows, pending.options.folder);
            currentEmails = mergeResult.emails;
            currentMethod = method;
            hasMoreEmails = pending.data.has_more === true;
            currentSkip = currentEmails.length;

            cacheEmailListResponse(pending.cacheKey, { ...pending.data, emails: currentEmails }, method, methodLabel, {
                remoteMethod
            });
            updateEmailListHeader(methodLabel, currentEmails.length);
            renderEmailList(currentEmails);
            if (previousScrollTop !== null) {
                const currentListElement = document.getElementById('emailList');
                if (currentListElement) {
                    currentListElement.scrollTop = previousScrollTop;
                }
            }
            scheduleEmailListLoadCheck(80);
            requestBodyRetentionForNewRows(newlySyncedRows, pending.options.folder);
            if (newlySyncedRows.length > 0) {
                scheduleNewEmailHighlightClear();
            }
            pendingNewMailSyncs.delete(syncKey);
            hideNewMailNotice();
            return true;
        }


        function applyMergedRemoteEmailSync(cacheKey, data, options = {}) {
            const syncKey = getPendingNewMailSyncKey(options.context?.account, options.context?.folder);
            if (options.announceNewRows === true && Number(data.new_count || 0) > 0) {
                return queuePendingNewMailSync(syncKey, cacheKey, data, options);
            }

            pendingNewMailSyncs.delete(syncKey);
            hideNewMailNotice();
            const mergedResult = mergeEmailListByStableKey(currentEmails, data.emails, options.folder);
            const { method, remoteMethod, methodLabel } = getEmailListMethodMetadata(data, options);
            currentEmails = mergedResult.emails;
            currentMethod = method;
            hasMoreEmails = data.has_more === true;
            currentSkip = currentEmails.length;
            cacheEmailListResponse(cacheKey, { ...data, emails: currentEmails }, method, methodLabel, { remoteMethod });
            updateEmailListHeader(methodLabel, currentEmails.length);
            renderEmailList(currentEmails);
            scheduleEmailListLoadCheck(80);
            return mergedResult;
        }

        async function tryRenderLocalRetainedEmails(email, cacheKey, options = {}) {
            if (!isNormalMailLocalRetentionEnabled()) {
                setMailSyncStatus('本地存储未启用');
                return false;
            }
            const context = options.context || { ...getCurrentMailboxContext(), viewSeq: mailboxViewSeq };
            const aggregated = context.aggregated === true;
            try {
                const requestedTop = Number.isFinite(Number(options.top))
                    ? Math.max(1, Number(options.top))
                    : getEmailFetchTop();
                // The aggregated endpoint limits a local page to 50 rows.
                const top = aggregated ? Math.min(requestedTop, 50) : requestedTop;
                const query = {
                    source: 'local',
                    folder: context.folder,
                    skip: 0,
                    top,
                    keyword: resolveEmailListKeyword()
                };
                const url = aggregated ? buildAggregatedEmailsUrl(query) : buildEmailListRequestUrl(email, query);
                const response = await fetchWithTimeout(url, {
                    cache: 'no-store',
                    timeoutMs: EMAIL_LIST_REQUEST_TIMEOUT_MS,
                    timeoutMessage: '读取本地保留邮件超时'
                });
                const data = await response.json();
                if (!isCurrentMailboxContext(context)) {
                    return false;
                }
                const retainedEmails = Array.isArray(data.emails) ? data.emails : [];
                if (!data.success || (!options.acceptEmpty && retainedEmails.length === 0)) {
                    return false;
                }

                if (options.mergeWithCurrentList === true) {
                    applyMergedRemoteEmailSync(cacheKey, data, {
                        method: 'local',
                        methodLabel: data.method || 'Local Retention',
                        folder: context.folder
                    });
                    return true;
                }

                applyEmailListResponse(cacheKey, data, {
                    method: aggregated ? 'aggregated' : 'local',
                    methodLabel: data.method || 'Local Retention',
                    aggregated,
                    requestSkip: 0,
                    requestTop: top,
                });
                return true;
            } catch (error) {
                return false;
            }
        }

        function buildBrowserMailFetchError(error) {
            const isTimeout = isTimeoutAbortError(error);
            const message = isTimeout
                ? '网络连接超时：邮件服务未在规定时间内响应，请检查网络、代理和服务地址'
                : '网络连接失败：浏览器无法连接邮件接口，请检查当前网络、代理和服务是否正常';
            return {
                code: isTimeout ? 'MAIL_NETWORK_TIMEOUT' : 'MAIL_NETWORK_FAILED',
                message,
                type: error?.name || 'NetworkError',
                status: isTimeout ? 504 : 0,
                category: 'network',
                details: error?.message || String(error || ''),
                trace_id: '-'
            };
        }

        function getFetchErrorMessage(error) {
            return buildBrowserMailFetchError(error).message;
        }

        function showBackgroundMailFetchErrorModal(context, details) {
            const errorFingerprint = Object.entries(details || {}).map(([method, error]) => {
                const value = error && typeof error === 'object'
                    ? (error.reason_code || error.code || error.type || error.message || 'unknown')
                    : String(error || 'unknown');
                return `${method}:${value}`;
            }).sort().join('|');
            const key = `${context?.account || ''}_${context?.folder || ''}:${errorFingerprint}`;
            const now = Date.now();
            if (
                key === lastBackgroundMailErrorModal.key
                && now - lastBackgroundMailErrorModal.shownAt < BACKGROUND_MAIL_ERROR_MODAL_COOLDOWN_MS
            ) {
                return;
            }

            lastBackgroundMailErrorModal = { key, shownAt: now };
            showEmailFetchErrorModal(details);
        }

        async function fetchRemoteEmails(email, cacheKey, options = {}) {
            const requestFolder = options.folder || currentFolder;
            const requestSkip = Number.isFinite(Number(options.skip)) ? Number(options.skip) : 0;
            const requestTop = Number.isFinite(Number(options.top)) ? Number(options.top) : 20;
            const requestKeyword = resolveEmailListKeyword(options);
            const aggregated = options.aggregated === true || isAggregatedInboxMode();
            const requestUrl = aggregated
                    ? buildAggregatedEmailsUrl({
                        skip: requestSkip,
                        top: requestTop,
                        folder: requestFolder,
                        source: options.source || '',
                        groupId: options.groupId,
                        keyword: requestKeyword
                    })
                    : buildEmailListRequestUrl(email, {
                        method: options.method || getRemoteMailboxMethodFallback(),
                        folder: requestFolder,
                        skip: requestSkip,
                        top: requestTop,
                        keyword: requestKeyword
                    });
            const response = await fetchWithTimeout(
                options.progressId
                    ? `${requestUrl}&progress_id=${encodeURIComponent(options.progressId)}&async=1`
                    : requestUrl,
                {
                    method: options.progressId ? 'POST' : 'GET',
                    ...(options.source === 'local' ? { cache: 'no-store' } : {}),
                    timeoutMs: EMAIL_LIST_REQUEST_TIMEOUT_MS,
                    timeoutMessage: '获取邮件超时，请检查网络、代理或账号配置后重试'
                }
            );
            let data;
            try {
                data = await response.json();
            } catch (error) {
                const status = Number(response.status) || 0;
                const timedOut = [408, 504, 524].includes(status);
                data = {
                    success: false,
                    error: {
                        code: timedOut ? 'MAIL_NETWORK_TIMEOUT' : 'MAIL_RESPONSE_INVALID',
                        message: timedOut
                            ? `邮件获取超时（HTTP ${status}），服务端或网关未及时响应，请稍后重试`
                            : `邮件接口返回异常（HTTP ${status || '未知'}），未收到有效的邮件数据，请稍后重试`,
                        type: 'HTTPResponseError',
                        status,
                        details: error?.message || String(error || '')
                    }
                };
            }

            if (data.pending && options.progressId) {
                data = await waitForManualMailFetch(options.progressId, options);
            }
            if (options.progressId) {
                invalidateTrustedJunkMoveCaches(data, email, options.groupId);
            }
            if (data.fetch_progress && typeof options.onProgress === 'function') {
                options.onProgress(data.fetch_progress);
            }
            if (typeof options.onResult === 'function') options.onResult(data);
            if (data.success) {
                if (!options.context || isCurrentMailboxContext(options.context)) {
                    if (options.keepSyncStatus !== true) {
                        setMailSyncStatus('');
                    }
                    if (options.mergeWithCurrentList === true) {
                        applyMergedRemoteEmailSync(cacheKey, data, options);
                    } else {
                        applyEmailListResponse(cacheKey, data, {
                            ...options,
                            aggregated,
                            requestSkip,
                            requestTop,
                            method: aggregated ? 'aggregated' : options.method,
                            methodLabel: aggregated
                                ? (data.method || '聚合')
                                : options.methodLabel
                        });
                        if (aggregated && data.partial && Array.isArray(data.account_errors) && data.account_errors.length) {
                            showToast(`部分账号拉取失败（${data.account_errors.length}）`, 'warning');
                        }
                    }
                    if (aggregated) {
                        syncCachesAfterAggregatedFetch(data, {
                            folder: requestFolder,
                            source: options.source || ''
                        });
                    }
                }
                return data;
            }

            if (options.context && !isCurrentMailboxContext(options.context)) return data;

            const fetchErrorDetails = aggregated
                ? buildAggregatedFetchErrorDetails(data)
                : (data.details || (data.error ? { error: data.error } : {}));
            if (options.preserveCurrentListOnError === true) {
                window._lastFetchErrorDetails = fetchErrorDetails;
                if (!options.context || isCurrentMailboxContext(options.context)) {
                    const errorMessage = data.error?.message
                        || (typeof data.error === 'string' ? data.error : '')
                        || '后台同步失败，已保留本地邮件列表';
                    setMailSyncStatus(`后台同步失败：${errorMessage}`);
                    showToast(errorMessage, 'error');
                    showBackgroundMailFetchErrorModal(options.context, fetchErrorDetails);
                }
                return false;
            }

            if (Object.keys(fetchErrorDetails).length > 0) {
                showEmailFetchErrorModal(fetchErrorDetails);
            } else {
                handleApiError(data, '获取邮件失败');
            }
            document.getElementById('emailList').innerHTML = renderEmptyStateMarkup(
                '⚠️',
                '获取邮件失败，<a href="javascript:void(0)" onclick="showEmailFetchErrorModal(window._lastFetchErrorDetails)" style="color:#409eff;text-decoration:underline;">点击查看详情</a>',
                {
                    allowHtml: true,
                    onAction: 'refreshEmails()',
                    actionTitle: '刷新邮件列表'
                }
            );
            window._lastFetchErrorDetails = fetchErrorDetails;
            return false;
        }

        function startBackgroundRemoteMailboxSync(email, cacheKey) {
            const context = {
                account: email,
                folder: currentFolder
            };
            const syncKey = `${context.account}_${context.folder}`;
            if (backgroundMailboxSyncs.has(syncKey)) {
                return;
            }

            setEmailListLoadingState(true, { background: true });
            const syncPromise = fetchRemoteEmails(email, cacheKey, {
                folder: context.folder,
                method: getRemoteMailboxMethodFallback(),
                context,
                mergeWithCurrentList: true,
                announceNewRows: true,
                preserveCurrentListOnError: true
            }).catch(error => {
                if (isCurrentMailboxContext(context)) {
                    const browserError = buildBrowserMailFetchError(error);
                    const errorMessage = getFetchErrorMessage(error);
                    setMailSyncStatus(`后台同步失败：${errorMessage}`);
                    showToast(errorMessage, 'error');
                    showBackgroundMailFetchErrorModal(context, { browser: browserError });
                }
            }).finally(() => {
                backgroundMailboxSyncs.delete(syncKey);
                if (isCurrentMailboxContext(context)) {
                    setEmailListLoadingState(false);
                }
            });
            backgroundMailboxSyncs.set(syncKey, syncPromise);
        }

        // 加载邮件列表
        async function loadEmails(email, forceRefresh = false) {
            const container = document.getElementById('emailList');
            const aggregated = isAggregatedInboxMode() || email === AGGREGATED_INBOX_ACCOUNT_KEY;
            const context = {
                account: aggregated ? AGGREGATED_INBOX_ACCOUNT_KEY : email,
                folder: currentFolder,
                aggregated,
                viewSeq: mailboxViewSeq,
            };
            const cacheAccountKey = aggregated
                ? getAggregatedInboxCacheAccountKey()
                : email;

            // 切换账号/刷新时清除选中状态
            selectedEmailIds.clear();
            updateEmailBatchActionBar();
            hideNewMailNotice();
            pendingNewMailSyncs.delete(getPendingNewMailSyncKey(cacheAccountKey, currentFolder));
            setMailSyncStatus('');

            const cacheKey = `${cacheAccountKey}_${currentFolder}`;
            const cache = !forceRefresh ? getEmailListCacheEntry(cacheAccountKey, currentFolder) : null;
            if (cache) {
                applyEmailListCache(cache, { scheduleLoadCheck: false });
                if (
                    isNormalMailLocalRetentionEnabled()
                    && (aggregated || isNormalMailboxListRequest())
                ) {
                    const mergeWithCurrentList = !aggregated && shouldHydrateEmailListFromLocalRetention(cache);
                    await tryRenderLocalRetainedEmails(email, cacheKey, {
                        context,
                        mergeWithCurrentList,
                        acceptEmpty: !mergeWithCurrentList && isNormalMailRetentionCache(cache),
                        top: Math.max(
                            getEmailFetchTop(),
                            Array.isArray(currentEmails) ? currentEmails.length : 0
                        )
                    });
                }
                return;
            }

            setEmailListLoadingState(true);
            currentSkip = 0;
            hasMoreEmails = true;
            container.innerHTML = '<div class="loading"><div class="loading-spinner"></div></div>';

            try {
                // 非强制刷新：单账号/聚合都只读本地（或空着等手动刷新），不自动打远程
                if (!forceRefresh) {
                    if (aggregated) {
                        if (isNormalMailLocalRetentionEnabled()) {
                            const localData = await fetchRemoteEmails(email, cacheKey, {
                                aggregated: true,
                                skip: 0,
                                top: getEmailFetchTop(),
                                source: 'local',
                                method: 'aggregated',
                                methodLabel: 'Local Retention',
                                context
                            });
                            if (!isCurrentMailboxContext(context)) {
                                return;
                            }
                            if (!localData || !localData.success || !(localData.emails || []).length) {
                                currentEmails = [];
                                currentMethod = 'aggregated';
                                hasMoreEmails = false;
                                currentSkip = 0;
                                setMailSyncStatus('本地暂无聚合缓存，可点击刷新从远程获取');
                                container.innerHTML = renderEmptyStateMarkup(
                                    '📭',
                                    '本地暂无聚合邮件缓存，请点击右上角刷新从远程获取',
                                    {
                                        onAction: 'refreshEmails()',
                                        actionTitle: '从远程刷新'
                                    }
                                );
                                updateEmailListHeader('Local', 0);
                            }
                        } else {
                            currentEmails = [];
                            currentMethod = 'aggregated';
                            hasMoreEmails = false;
                            currentSkip = 0;
                            setMailSyncStatus('未开启本地保留，请手动刷新远程聚合');
                            container.innerHTML = renderEmptyStateMarkup(
                                '📭',
                                '聚合收件箱不会自动拉远程，请点击右上角刷新',
                                {
                                    onAction: 'refreshEmails()',
                                    actionTitle: '从远程刷新'
                                }
                            );
                            updateEmailListHeader('聚合', 0);
                        }
                        return;
                    }

                    if (
                        isNormalMailboxListRequest()
                        && isNormalMailLocalRetentionEnabled()
                    ) {
                        const renderedLocal = await tryRenderLocalRetainedEmails(email, cacheKey);
                        if (!renderedLocal) {
                            currentEmails = [];
                            currentMethod = 'local';
                            hasMoreEmails = false;
                            currentSkip = 0;
                            setMailSyncStatus('本地暂无缓存，可点击刷新从远程获取');
                            container.innerHTML = renderEmptyStateMarkup(
                                '📭',
                                '本地暂无邮件缓存，请点击右上角刷新从远程获取',
                                {
                                    onAction: 'refreshEmails()',
                                    actionTitle: '从远程刷新'
                                }
                            );
                            updateEmailListHeader('Local', 0);
                        }
                        return;
                    }
                }

                await fetchRemoteEmails(email, cacheKey, {
                    aggregated,
                    skip: 0,
                    top: getEmailFetchTop(),
                    method: aggregated ? 'aggregated' : undefined,
                    context
                });
            } catch (error) {
                if (!isCurrentMailboxContext(context)) {
                    return;
                }
                const browserError = buildBrowserMailFetchError(error);
                const errorMessage = getFetchErrorMessage(error);
                setMailSyncStatus('');
                showEmailFetchErrorModal({ browser: browserError });
                container.innerHTML = renderEmptyStateMarkup('⚠️', errorMessage, {
                    onAction: 'refreshEmails()',
                    actionTitle: '刷新邮件列表'
                });
            } finally {
                if (isCurrentMailboxContext(context)) {
                    setEmailListLoadingState(false);
                }
            }
        }

        // 渲染邮件列表
        // Selected email IDs
        let selectedEmailIds = new Set();
        let pendingReadEmailIds = new Set();
        let isBatchSelectMode = false;
        let highlightedNewEmailKeys = new Set();
        const requestedBodyRetentionKeys = new Set();
        const BODY_RETENTION_REQUEST_LIMIT = 5;

        function hideNewMailNotice() {
            const notice = document.getElementById('newMailNotice');
            if (!notice) {
                return;
            }

            notice.hidden = true;
            notice.innerHTML = '';
            notice.dataset.syncKey = '';
            notice.removeAttribute('role');
            notice.removeAttribute('tabindex');
            notice.onclick = null;
            notice.onkeydown = null;
        }

        function getNewMessageIdKeys(newMessageIds, fallbackFolder = currentFolder) {
            return new Set(
                (newMessageIds || [])
                    .map(item => getEmailMessageStableKey(item, fallbackFolder))
                    .filter(Boolean)
            );
        }

        function collectNewlySyncedEmailRows(data, mergeResult, fallbackFolder = currentFolder) {
            const newMessageKeys = getNewMessageIdKeys(data.new_message_ids, fallbackFolder);
            const candidateRows = Array.isArray(data.emails) ? data.emails : [];
            const rows = candidateRows.filter(emailItem => {
                const key = getEmailMessageStableKey(emailItem, fallbackFolder);
                return key && newMessageKeys.has(key);
            });

            if (rows.length > 0) {
                return rows;
            }
            return Number(data.new_count || 0) > 0 ? mergeResult.newEmails : [];
        }

        function showNewMailNotice(newCount, syncKey = getPendingNewMailSyncKey()) {
            const notice = document.getElementById('newMailNotice');
            if (!notice || newCount <= 0) {
                hideNewMailNotice();
                return;
            }

            const acceptPendingSync = () => applyPendingNewMailSync(syncKey);
            notice.hidden = false;
            notice.setAttribute('role', 'button');
            notice.setAttribute('tabindex', '0');
            notice.dataset.syncKey = syncKey;
            notice.onclick = acceptPendingSync;
            notice.onkeydown = event => {
                if (event.key === 'Enter' || event.key === ' ') {
                    event.preventDefault();
                    acceptPendingSync();
                }
            };
            notice.replaceChildren();
            const message = document.createElement('span');
            message.textContent = `有 ${Number(newCount)} 封新邮件已同步`;
            const hint = document.createElement('span');
            hint.className = 'new-mail-notice__hint';
            hint.textContent = '点击显示';
            notice.append(message, hint);
        }


        function markNewlySyncedEmailRows(rows, fallbackFolder = currentFolder) {
            highlightedNewEmailKeys = new Set();
            rows.forEach(emailItem => {
                const key = getEmailMessageStableKey(emailItem, fallbackFolder);
                if (key) {
                    highlightedNewEmailKeys.add(key);
                }
            });
        }

        function scheduleNewEmailHighlightClear() {
            window.setTimeout(() => {
                highlightedNewEmailKeys = new Set();
                document.querySelectorAll('.email-item.newly-synced').forEach(item => {
                    item.classList.remove('newly-synced');
                });
            }, NEW_EMAIL_HIGHLIGHT_CLEAR_DELAY_MS);
        }

        function announceNewlySyncedEmailRows(data, rows, fallbackFolder = currentFolder, syncKey = getPendingNewMailSyncKey()) {
            const reportedCount = Number(data.new_count || 0);
            const visibleCount = reportedCount > 0 ? reportedCount : rows.length;
            if (visibleCount <= 0) {
                hideNewMailNotice();
                return;
            }

            showNewMailNotice(visibleCount, syncKey);
        }

        function buildBodyRetentionItems(rows, fallbackFolder = currentFolder) {
            const method = getRemoteMailboxMethodFallback();
            return (rows || [])
                .map(emailItem => ({
                    id: String(emailItem?.id || '').trim(),
                    folder: String(emailItem?.folder || fallbackFolder || 'inbox'),
                    id_mode: String(emailItem?.id_mode || '').trim(),
                    method,
                    account_email: getEmailAccountAddress(emailItem)
                }))
                .filter(item => item.id);
        }

        function getUnrequestedBodyRetentionItems(rows, fallbackFolder = currentFolder) {
            const items = buildBodyRetentionItems(rows, fallbackFolder);
            const unrequestedItems = items.filter(item => {
                const key = getEmailMessageStableKey(item, fallbackFolder);
                return key && !requestedBodyRetentionKeys.has(key);
            });
            return unrequestedItems.slice(0, BODY_RETENTION_REQUEST_LIMIT);
        }

        function requestBodyRetentionForNewRows(rows, fallbackFolder = currentFolder) {
            const items = getUnrequestedBodyRetentionItems(rows, fallbackFolder);
            if (!items.length || isTempEmailGroup || !isNormalMailLocalRetentionEnabled()) {
                return;
            }
            if (!isAggregatedInboxMode() && !currentAccount) {
                return;
            }

            const requestedKeys = items
                .map(item => getEmailMessageStableKey(item, fallbackFolder))
                .filter(Boolean);
            requestedKeys.forEach(key => requestedBodyRetentionKeys.add(key));

            const groupedItems = new Map();
            items.forEach(item => {
                const accountEmail = String(item.account_email || (!isAggregatedInboxMode() ? currentAccount : '')).trim();
                if (!accountEmail) {
                    return;
                }
                if (!groupedItems.has(accountEmail)) {
                    groupedItems.set(accountEmail, []);
                }
                groupedItems.get(accountEmail).push(item);
            });
            if (!groupedItems.size) {
                requestedKeys.forEach(key => requestedBodyRetentionKeys.delete(key));
                return;
            }

            groupedItems.forEach((accountItems, accountEmail) => {
                fetch('/api/emails/retain-bodies', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        email: accountEmail,
                        folder: fallbackFolder,
                        method: getRemoteMailboxMethodFallback(),
                        items: accountItems
                    })
                }).then(response => {
                    if (!response.ok) {
                        throw new Error(`Retained body request failed with status ${response.status}`);
                    }
                    return response.json().catch(() => ({ success: true }));
                }).then(data => {
                    if (data && data.success === false) {
                        throw new Error(data.error || 'Retained body request failed');
                    }
                }).catch(error => {
                    accountItems.forEach(item => {
                        const key = getEmailMessageStableKey(item, fallbackFolder);
                        if (key) {
                            requestedBodyRetentionKeys.delete(key);
                        }
                    });
                    console.warn('Retained mail body background fetch failed:', error);
                });
            });
        }

        function buildEmailDetailRequestUrl(messageId, folder, selectedEmail = {}) {
            const accountEmail = getEmailAccountAddress(selectedEmail)
                || (!isAggregatedInboxMode() ? currentAccount : '');
            const query = new URLSearchParams({
                method: getCurrentEmailRemoteActionMethod(selectedEmail),
                folder
            });
            if (
                !isTempEmailGroup
                && currentMethod !== 'cloudflare-admin'
                && typeof isNormalMailLocalRetentionEnabled === 'function'
                && isNormalMailLocalRetentionEnabled()
            ) {
                query.set('prefer_local', '1');
            }
            appendEmailIdModeParam(query, selectedEmail);
            return `/api/email/${encodeURIComponent(accountEmail)}/${encodeURIComponent(messageId)}?${query.toString()}`;
        }

        function getRecipientDisplayLabel(emailItem) {
            if (isTempEmailGroup && currentMethod !== 'cloudflare-admin') {
                return '';
            }

            const accountAddress = getEmailAccountAddress(emailItem);
            const normalizedCurrentAccount = String(
                isAggregatedInboxMode() ? accountAddress : (currentAccount || '')
            ).trim().toLowerCase();
            const toValue = String(emailItem?.to || '').trim();
            if (!normalizedCurrentAccount || !toValue) {
                return '';
            }

            const recipientCandidates = toValue.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi) || [];
            const recipients = recipientCandidates.length > 0
                ? recipientCandidates.map(recipient => recipient.trim().toLowerCase())
                : [toValue.toLowerCase()];

            if (recipients.includes(normalizedCurrentAccount)) {
                return '';
            }

            return `to: ${toValue}`;
        }

        function getEmailFolderBadgeClass(emailItem) {
            const canonical = typeof getCanonicalMailFolder === 'function'
                ? getCanonicalMailFolder(emailItem?.folder)
                : String(emailItem?.folder || '').trim();
            const lower = String(canonical || '').toLowerCase();
            if (['inbox', 'junkemail', 'deleteditems'].includes(lower)) {
                return lower;
            }
            if (lower.startsWith('graph:') || lower.startsWith('imap:')) {
                return 'custom';
            }
            return 'other';
        }

        function getEmailSourceLabel(emailItem) {
            if (currentMethod === 'cloudflare-admin') {
                return 'Cloudflare';
            }
            if (isTempEmailGroup || currentFolder !== 'all' || !emailItem?.folder) {
                return '';
            }
            return getFolderDisplayName(emailItem?.folder);
        }

        function formatAttachmentSize(size) {
            const numericSize = Number(size) || 0;
            if (numericSize < 1024) {
                return `${numericSize} B`;
            }
            if (numericSize < 1024 * 1024) {
                return `${(numericSize / 1024).toFixed(1).replace(/\.0$/, '')} KB`;
            }
            return `${(numericSize / (1024 * 1024)).toFixed(1).replace(/\.0$/, '')} MB`;
        }

        function appendEmailIdModeParam(query, email) {
            const idMode = String(email?.id_mode || email?.idMode || '').trim().toLowerCase();
            if (idMode) {
                query.set('id_mode', idMode);
            }
        }

        function buildAttachmentDownloadUrl(email, attachment) {
            const accountEmail = getEmailAccountAddress(email)
                || (!isAggregatedInboxMode() ? currentAccount : '');
            const query = new URLSearchParams();
            query.set('method', getCurrentEmailRemoteActionMethod(email));
            query.set('folder', email?.folder || currentFolder || 'inbox');
            appendEmailIdModeParam(query, email);
            return `/api/email/${encodeURIComponent(accountEmail)}/${encodeURIComponent(email.id)}/attachments/${encodeURIComponent(attachment.id)}?${query.toString()}`;
        }

        function buildAttachmentInlineUrl(email, attachment) {
            const url = buildAttachmentDownloadUrl(email, attachment);
            return `${url}&inline=1`;
        }

        function getTrustedEmailInlineImageUrls(email, inlineImagesByCid = new Map()) {
            const accountEmail = getEmailAccountAddress(email)
                || (!isAggregatedInboxMode() ? currentAccount : '');
            const messageId = String(email?.id || '');
            const attachments = Array.isArray(email?.attachments) ? email.attachments : [];
            if (!accountEmail || !messageId) return [];

            const trustedUrls = new Set();
            attachments.forEach(attachment => {
                if (!attachment?.id) return;
                const contentType = String(attachment?.content_type || attachment?.contentType || '').toLowerCase();
                const inline = [attachment?.is_inline, attachment?.isInline]
                    .some(value => value === true || value === 1 || String(value).toLowerCase() === 'true');
                const contentId = normalizeEmailContentId(attachment?.content_id || attachment?.contentId);
                // 有些 IMAP/旧缓存不提供 MIME 或 is_inline，但 Content-ID 仍是附件元数据中的内嵌引用。
                if (!contentType.startsWith('image/') && !inline && !contentId) return;

                for (const candidate of [attachment.inline_image_url, buildAttachmentInlineUrl(email, attachment)]) {
                    const trustedUrl = validateEmailInlineAttachmentUrl(candidate, email, accountEmail, messageId, attachment);
                    if (!trustedUrl) continue;
                    trustedUrls.add(trustedUrl);
                    const cidKeys = [
                        contentId,
                        normalizeEmailContentId(attachment?.name),
                        contentId.includes('@') ? normalizeEmailContentId(contentId.split('@', 1)[0]) : '',
                    ].filter(Boolean);
                    cidKeys.forEach(key => {
                        if (!inlineImagesByCid.has(key)) inlineImagesByCid.set(key, trustedUrl);
                    });
                    break;
                }
            });
            return [...trustedUrls];
        }

        function validateEmailInlineAttachmentUrl(value, email, accountEmail, messageId, attachment) {
            if (!value || !String(accountEmail || '').trim() || !String(messageId || '').trim()
                || !attachment?.id || !window.location?.origin) return '';
            try {
                const url = new URL(String(value), window.location.origin);
                if (url.origin !== window.location.origin || !['http:', 'https:'].includes(url.protocol)
                    || url.username || url.password || url.hash) return '';

                const decodedPath = decodeURIComponent(url.pathname);
                const expectedPath = `/api/email/${accountEmail}/${messageId}/attachments/${String(attachment.id)}`;
                if (decodedPath !== expectedPath) return '';

                const allowedQueryKeys = new Set(['method', 'folder', 'id_mode', 'inline']);
                const queryValues = new Map();
                for (const [key, queryValue] of url.searchParams.entries()) {
                    if (!allowedQueryKeys.has(key) || queryValues.has(key)) return '';
                    queryValues.set(key, queryValue);
                }
                const method = String(queryValues.get('method') || '').toLowerCase();
                if (!['graph', 'imap'].includes(method)
                    || !String(queryValues.get('folder') || '').trim()
                    || queryValues.get('inline') !== '1') return '';
                return url.href;
            } catch (error) {
                return '';
            }
        }

        function getEmailPrivacyInlineImageOptions(email) {
            const inlineImagesByCid = new Map();
            const inlineImageUrls = getTrustedEmailInlineImageUrls(email, inlineImagesByCid);
            return { inlineImageUrls, inlineImagesByCid };
        }

        function normalizeEmailContentId(value) {
            let text = String(value || '').trim();
            if (!text) {
                return '';
            }
            try {
                text = decodeURIComponent(text);
            } catch (error) {
                // keep raw value
            }
            return text.replace(/^<|>$/g, '').trim().toLowerCase();
        }

        function resolveCidAttachment(email, cidValue, imgEl) {
            const attachments = Array.isArray(email?.attachments) ? email.attachments : [];
            const cid = normalizeEmailContentId(cidValue);
            if (!cid) {
                return null;
            }

            const byCid = new Map();
            const byName = new Map();
            const imageAttachments = [];
            attachments.forEach((attachment) => {
                if (!attachment?.id) {
                    return;
                }
                const contentId = normalizeEmailContentId(attachment.content_id || attachment.contentId);
                if (contentId && !byCid.has(contentId)) {
                    byCid.set(contentId, attachment);
                }
                const name = String(attachment.name || '').trim().toLowerCase();
                if (name && !byName.has(name)) {
                    byName.set(name, attachment);
                }
                const contentType = String(attachment.content_type || attachment.contentType || '').toLowerCase();
                if (contentType.startsWith('image/') || attachment.is_inline || attachment.isInline) {
                    imageAttachments.push(attachment);
                }
            });

            if (byCid.has(cid)) {
                return byCid.get(cid);
            }
            if (byName.has(cid)) {
                return byName.get(cid);
            }
            const localPart = cid.split('@')[0].trim().toLowerCase();
            if (localPart && byName.has(localPart)) {
                return byName.get(localPart);
            }

            const altName = String(imgEl?.getAttribute?.('alt') || '').trim().toLowerCase();
            if (altName && byName.has(altName)) {
                return byName.get(altName);
            }
            if (imageAttachments.length === 1) {
                return imageAttachments[0];
            }
            return null;
        }

        function rewriteEmailHtmlInlineImages(html, email, privacyOptions = null) {
            if (!html || !/cid:/i.test(html)) {
                return html;
            }
            const inlineOptions = privacyOptions || getEmailPrivacyInlineImageOptions(email);

            const replaceCidReference = (prefix, cidRaw, quote, isCssUrl) => {
                let cid = String(cidRaw || '').trim();
                try {
                    cid = decodeURIComponent(cid);
                } catch (error) {
                    // keep raw value
                }
                const attachment = resolveCidAttachment(email, cid, null);
                if (!attachment?.id) {
                    return null;
                }
                const accountEmail = getEmailAccountAddress(email)
                    || (!isAggregatedInboxMode() ? currentAccount : '');
                const messageId = String(email?.id || '');
                const verifiedAttachmentUrl = [attachment.inline_image_url, buildAttachmentInlineUrl(email, attachment)]
                    .map(candidate => validateEmailInlineAttachmentUrl(candidate, email, accountEmail, messageId, attachment))
                    .find(Boolean);
                const url = inlineOptions.inlineImagesByCid?.get(normalizeEmailContentId(cid))
                    || verifiedAttachmentUrl;
                if (!url) return null;
                if (isCssUrl) {
                    return `${prefix}${url}${quote || ''})`;
                }
                return `${prefix}${url}${quote || ''}`;
            };

            let rewritten = String(html).replace(
                /(\bsrc\s*=\s*(["']))\s*cid:([^"']+)\2/gi,
                (match, prefix, quote, cid) => replaceCidReference(prefix, cid, quote, false) || match
            );
            rewritten = rewritten.replace(
                /(url\(\s*(["']?))\s*cid:([^"')\s]+)\2\s*\)/gi,
                (match, prefix, quote, cid) => replaceCidReference(prefix, cid, quote, true) || match
            );
            return rewritten;
        }

        function buildAllAttachmentsDownloadUrl(email) {
            const accountEmail = getEmailAccountAddress(email)
                || (!isAggregatedInboxMode() ? currentAccount : '');
            const query = new URLSearchParams();
            query.set('method', getCurrentEmailRemoteActionMethod(email));
            query.set('folder', email?.folder || currentFolder || 'inbox');
            appendEmailIdModeParam(query, email);
            return `/api/email/${encodeURIComponent(accountEmail)}/${encodeURIComponent(email.id)}/attachments/download-all?${query.toString()}`;
        }

        function parseDownloadFilename(response, fallbackFilename) {
            const disposition = response.headers.get('content-disposition') || '';
            const encodedMatch = disposition.match(/filename\*=UTF-8''([^;]+)/i);
            if (encodedMatch) {
                try {
                    return decodeURIComponent(encodedMatch[1].trim().replace(/^"|"$/g, '')) || fallbackFilename;
                } catch (error) {
                    return fallbackFilename;
                }
            }

            const filenameMatch = disposition.match(/filename="?([^";]+)"?/i);
            return filenameMatch ? filenameMatch[1] : fallbackFilename;
        }

        function triggerAttachmentDownload(blob, filename) {
            const url = window.URL.createObjectURL(blob);
            const link = document.createElement('a');
            link.href = url;
            link.download = filename || 'attachment';
            link.style.display = 'none';
            document.body.appendChild(link);
            link.click();
            link.remove();
            window.setTimeout(() => window.URL.revokeObjectURL(url), 1000);
        }

        function setAttachmentDownloadState(link, isDownloading) {
            link.dataset.downloading = isDownloading ? 'true' : 'false';
            link.classList.toggle('is-downloading', isDownloading);
            link.setAttribute('aria-busy', isDownloading ? 'true' : 'false');

            if (link.classList.contains('email-attachments__download-all')) {
                if (!link.dataset.defaultLabel) {
                    link.dataset.defaultLabel = link.textContent.trim() || '全部下载';
                }
                link.textContent = isDownloading ? '打包中...' : link.dataset.defaultLabel;
                return;
            }

            const action = link.querySelector('.email-attachment-item__action');
            if (action) {
                action.textContent = isDownloading ? '下载中...' : '下载';
            }
        }

        async function downloadEmailAttachmentFile(event, link) {
            event.preventDefault();
            if (!link || link.dataset.downloading === 'true') {
                return;
            }

            const isDownloadAll = link.classList.contains('email-attachments__download-all');
            const fallbackFilename = link.getAttribute('download') || (isDownloadAll ? 'attachments.zip' : 'attachment');
            const pendingMessage = isDownloadAll ? '正在打包附件...' : '正在下载附件...';
            const failureMessage = isDownloadAll ? '全部附件下载失败' : '附件下载失败';
            const successMessage = isDownloadAll ? '附件已打包，下载已开始' : '附件下载已开始';

            setAttachmentDownloadState(link, true);
            showToast(pendingMessage, 'info');

            try {
                const response = await fetch(link.href, {
                    method: 'GET',
                    cache: 'no-store',
                    credentials: 'same-origin'
                });
                const contentType = response.headers.get('content-type') || '';
                const disposition = response.headers.get('content-disposition') || '';
                const isFileResponse = /attachment/i.test(disposition);

                if (!response.ok || (!isFileResponse && contentType.includes('application/json'))) {
                    const data = contentType.includes('application/json')
                        ? await response.json().catch(() => null)
                        : null;
                    if (data) {
                        handleApiError(data, failureMessage);
                    } else {
                        showToast(`${failureMessage}（HTTP ${response.status}）`, 'error');
                    }
                    return;
                }

                const blob = await response.blob();
                triggerAttachmentDownload(blob, parseDownloadFilename(response, fallbackFilename));
                showToast(successMessage, 'success');
            } catch (error) {
                showToast(`${failureMessage}，请检查网络后重试`, 'error');
            } finally {
                setAttachmentDownloadState(link, false);
            }
        }

        function renderAttachmentSection(email) {
            const attachments = Array.isArray(email?.attachments) ? email.attachments : [];
            if (attachments.length === 0) {
                return '';
            }

            return `
                <section class="email-attachments" aria-label="邮件附件">
                    <div class="email-attachments__header">
                        <div class="email-attachments__summary">
                            <div class="email-attachments__title">附件</div>
                            <div class="email-attachments__count">${attachments.length} 个</div>
                        </div>
                        ${attachments.length > 1 ? `
                            <a class="email-attachments__download-all"
                               href="${buildAllAttachmentsDownloadUrl(email)}"
                               download="attachments.zip"
                               onclick="downloadEmailAttachmentFile(event, this)">全部下载</a>
                        ` : ''}
                    </div>
                    <div class="email-attachments__list">
                        ${attachments.map(attachment => `
                            <a class="email-attachment-item"
                               href="${buildAttachmentDownloadUrl(email, attachment)}"
                               download="${escapeHtml(attachment.name || 'attachment')}"
                               onclick="downloadEmailAttachmentFile(event, this)">
                                <span class="email-attachment-item__icon" aria-hidden="true">📎</span>
                                <span class="email-attachment-item__content">
                                    <span class="email-attachment-item__name">${escapeHtml(attachment.name || 'attachment')}</span>
                                    <span class="email-attachment-item__meta">
                                        ${attachment.is_inline ? '<span class="email-attachment-item__badge">内联</span>' : ''}
                                        <span>${formatAttachmentSize(attachment.size)}</span>
                                        <span>${escapeHtml(attachment.content_type || 'application/octet-stream')}</span>
                                    </span>
                                </span>
                                <span class="email-attachment-item__action">下载</span>
                            </a>
                        `).join('')}
                    </div>
                </section>
            `;
        }

        function emailHasAiDraft(email) {
            return email?.has_ai_draft === true
                || email?.has_ai_draft === 1
                || String(email?.has_ai_draft || '').toLowerCase() === 'true';
        }

        function renderEmailAiDraftBadge() {
            return '<span class="email-ai-draft-badge" title="已有智能回复草稿">智</span>';
        }

        function markEmailHasAiDraft(messageId) {
            const targetId = String(messageId || '').trim();
            if (!targetId) {
                return;
            }
            const markList = (list) => {
                if (!Array.isArray(list)) {
                    return;
                }
                list.forEach((email) => {
                    if (String(email?.id || email?.message_id || '') === targetId) {
                        email.has_ai_draft = true;
                    }
                });
            };
            markList(currentEmails);
            Object.values(emailListCache || {}).forEach((entry) => markList(entry?.emails));
            const item = Array.from(document.querySelectorAll('.email-item[data-email-id]'))
                .find((el) => String(el.dataset.emailId || '') === targetId);
            if (!item || item.querySelector('.email-ai-draft-badge')) {
                return;
            }
            const row = item.querySelector('.email-subject-row');
            if (row) {
                row.insertAdjacentHTML('beforeend', renderEmailAiDraftBadge());
            }
        }

        function renderEmailList(emails) {
            const container = document.getElementById('emailList');
            const renderedSource = getRenderedEmailListSource(emails);
            const sourceEmails = normalizeEmailListItems(renderedSource);
            const visibleEmails = isTempEmailGroup || currentMethod === 'cloudflare-admin'
                ? sourceEmails
                : getVisibleEmailsForCurrentFilter(sourceEmails);

            if (visibleEmails.length === 0) {
                const keyword = getEmailSearchKeyword();
                const emptyStateText = isTempEmailGroup
                    ? '暂无邮件'
                    : (keyword
                        ? (keywordSearchLoading ? '正在搜索邮箱…' : '没有找到匹配的邮件')
                        : (currentEmailStatusFilter !== 'all' && sourceEmails.length > 0
                            ? '当前筛选下没有邮件'
                            : `${getFolderDisplayName(currentFolder)}为空`));
                const emptyPrefix = currentMethod === 'cloudflare-admin' && typeof renderCloudflareGlobalFilterBar === 'function'
                    ? renderCloudflareGlobalFilterBar()
                    : '';
                container.innerHTML = emptyPrefix + renderEmptyStateMarkup('📭', emptyStateText, {
                    onAction: 'refreshEmails()',
                    actionTitle: '刷新邮件列表'
                });
                selectedEmailIds.clear();
                currentEmailId = null;
                updateEmailBatchActionBar();
                updateEmailCountDisplay();
                return;
            }

            bindEmailListDelegatedEvents();
            const listPrefix = currentMethod === 'cloudflare-admin' && typeof renderCloudflareGlobalFilterBar === 'function'
                ? renderCloudflareGlobalFilterBar()
                : '';

            container.innerHTML = listPrefix + visibleEmails.map((email) => {
                const sourceIndex = sourceEmails.indexOf(email);
                const selectionKey = getEmailSelectionKey(email);
                const isChecked = selectedEmailIds.has(selectionKey);
                const isActive = currentEmailId === selectionKey || currentEmailId === email.id;
                const recipientDisplayLabel = getRecipientDisplayLabel(email);
                const sourceLabel = getEmailSourceLabel(email);
                const accountLabel = isAggregatedInboxMode() ? getEmailAccountAddress(email) : '';
                const accountRemark = isAggregatedInboxMode()
                    ? String(email.account_remark || email.accountRemark || '').trim()
                    : '';
                const hasAttachments = Boolean(email.has_attachments);
                const isFlagged = isEmailFlagged(email);
                const isNewlySynced = highlightedNewEmailKeys.has(getEmailMessageStableKey(email));
                return `
                <div class="email-item ${isEmailUnread(email) ? 'unread' : ''} ${isActive ? 'active' : ''} ${isNewlySynced ? 'newly-synced' : ''}"
                     data-email-id="${escapeHtml(String(email.id || ''))}"
                     data-email-selection-key="${escapeHtml(selectionKey)}"
                     data-email-index="${sourceIndex}">
                    <div class="email-checkbox-wrapper" data-email-selection-key="${escapeHtml(selectionKey)}">
                        <input type="checkbox" class="email-checkbox" ${isChecked ? 'checked' : ''} style="pointer-events: none;">
                    </div>
                    <div class="email-body">
                        <div class="email-top-row">
                            <div class="email-top-main">
                                ${isEmailUnread(email) ? '<span class="email-unread-dot" title="未读" aria-label="未读"></span>' : ''}
                                <div class="email-sender-block">
                                    <div class="email-from" title="${escapeHtml(email.from || '未知发件人')}">${escapeHtml(email.from || '未知发件人')}</div>
                                    ${recipientDisplayLabel ? `<div class="email-recipient" title="${escapeHtml(recipientDisplayLabel)}">${escapeHtml(recipientDisplayLabel)}</div>` : ''}
                                </div>
                                ${hasAttachments ? '<span class="email-attachment-indicator" title="含附件" aria-label="含附件">📎</span>' : ''}
                                ${sourceLabel ? `<span class="email-folder-badge email-folder-badge--${escapeHtml(getEmailFolderBadgeClass(email))}">${escapeHtml(sourceLabel)}</span>` : ''}
                            </div>
                            <div style="display:flex;align-items:center;gap:8px;">
                                ${!isTempEmailGroup ? `<button type="button" class="email-flag-btn ${isFlagged ? 'is-flagged' : ''}" data-email-flag-toggle="true" data-email-index="${sourceIndex}" title="${isFlagged ? '取消 Flag' : '标记 Flag'}" aria-label="${isFlagged ? '取消 Flag' : '标记 Flag'}">${isFlagged ? '★' : '☆'}</button>` : ''}
                                <div class="email-date">${formatDate(email.date)}</div>
                            </div>
                        </div>
                        ${accountLabel ? `<div class="email-account-meta">
                            <div class="email-account-label" title="${escapeHtml(accountLabel)}">${escapeHtml(accountLabel)}</div>
                            ${accountRemark ? renderColoredRemarkMarkup(accountRemark, 'email-account-remark') : ''}
                        </div>` : ''}
                        <div class="email-subject-row">
                            <div class="email-subject">${escapeHtml(email.subject || '无主题')}</div>
                            ${isShopifyOrderEmail(email) ? renderShopifyOrderBadge() : ''}
                            ${isSelfCopyEmail(email) ? renderSelfCopyBadge() : ''}
                            ${emailHasAiDraft(email) ? renderEmailAiDraftBadge() : ''}
                        </div>
                        <div class="email-preview">${escapeHtml((email.body_preview || '').trim() || '暂无预览内容')}</div>
                        ${String(email.note || '').trim() ? `<div class="email-note-snippet" title="${escapeHtml(String(email.note).trim())}">${escapeHtml(String(email.note).trim())}</div>` : ''}
                    </div>
                </div>
            `}).join('');

            updateEmailBatchActionBar();
            updateEmailCountDisplay();
        }

        function findEmailItemBySelectionKey(selectionKey) {
            const key = String(selectionKey || '');
            if (!key) {
                return null;
            }
            return Array.from(document.querySelectorAll('.email-item[data-email-selection-key]'))
                .find(item => String(item.dataset.emailSelectionKey || '') === key)
                || null;
        }

        function setEmailSelectionState(selectionKey, selected, emailItem = null) {
            const key = String(selectionKey || '');
            if (!key) {
                return;
            }

            if (selected) {
                selectedEmailIds.add(key);
            } else {
                selectedEmailIds.delete(key);
            }

            const targetItem = emailItem || findEmailItemBySelectionKey(key);
            const checkbox = targetItem?.querySelector?.('.email-checkbox');
            if (checkbox) {
                checkbox.checked = selected;
            }
            updateEmailBatchActionBar();
        }

        function handleEmailListClick(event) {
            const flagBtn = event.target.closest('[data-email-flag-toggle="true"]');
            if (flagBtn) {
                event.stopPropagation();
                const index = Number(flagBtn.dataset.emailIndex);
                const flaggedEmail = findEmailForListAction(flagBtn.closest('.email-item')?.dataset?.emailId, index);
                if (flaggedEmail) {
                    void toggleEmailFlag(flaggedEmail);
                }
                return;
            }

            const checkboxWrapper = event.target.closest('.email-checkbox-wrapper[data-email-selection-key], .email-checkbox-wrapper[data-email-id]');
            if (checkboxWrapper) {
                event.stopPropagation();
                const selectionKey = checkboxWrapper.dataset.emailSelectionKey || checkboxWrapper.dataset.emailId;
                toggleEmailSelection(selectionKey, checkboxWrapper.closest('.email-item'));
                return;
            }

            const emailItem = event.target.closest('.email-item[data-email-id]');
            if (!emailItem || !emailItem.parentElement?.contains(event.target)) {
                return;
            }

            const emailId = emailItem.dataset.emailId || '';
            const emailIndex = Number(emailItem.dataset.emailIndex || 0);
            // 行点击只打开详情；勾选仅由复选框区域负责
            if (currentMethod === 'cloudflare-admin') {
                getCloudflareGlobalMessageDetail(emailId, emailIndex);
            } else if (isTempEmailGroup) {
                getTempEmailDetail(emailId, emailIndex);
            } else {
                selectEmail(emailId, emailIndex, emailItem.dataset.emailSelectionKey);
            }
        }

        function bindEmailListDelegatedEvents() {
            const container = document.getElementById('emailList');
            if (!container) {
                return;
            }
            if (container.dataset.emailListClickBound !== 'true') {
                container.dataset.emailListClickBound = 'true';
                container.addEventListener('click', handleEmailListClick);
            }
            if (container.dataset.emailListContextBound !== 'true') {
                container.dataset.emailListContextBound = 'true';
                container.addEventListener('contextmenu', handleEmailListContextMenu);
            }
        }

        const EMAIL_NOTE_MAX_LENGTH = 2000;

        function getEmailNoteText(email) {
            return String(email?.note || email?.contact_note || '').trim();
        }

        function resolveEmailNoteAccountEmail(email) {
            return getEmailAccountAddress(email) || String(currentAccount || '').trim();
        }

        function extractEmailNoteAddress(value) {
            if (!value) return '';
            if (typeof value === 'object') {
                const nested = value.emailAddress || value;
                return String(nested.address || nested.email || '').trim().toLowerCase();
            }
            const match = String(value).match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
            return match ? match[0].toLowerCase() : '';
        }

        function isEmailNoteShopifyPlatformAddress(address) {
            if (typeof isShopifyPlatformAddress === 'function') {
                return isShopifyPlatformAddress(address);
            }
            const value = String(address || '').trim().toLowerCase();
            return /(?:^|@)(?:[a-z0-9-]+\.)*(?:shopify\.com|shopifyemail\.com)$/i.test(value);
        }

        function resolveEmailNoteContact(email) {
            if (!email) return '';
            const accountEmail = extractEmailNoteAddress(resolveEmailNoteAccountEmail(email));
            const preferred = (typeof resolveComposeReplyTo === 'function')
                ? extractEmailNoteAddress(resolveComposeReplyTo(email))
                : '';
            const candidates = [
                preferred,
                email.contact_email,
                email.reply_to,
                email.from || email.sender,
                email.to,
            ];
            for (const candidate of candidates) {
                const address = extractEmailNoteAddress(candidate);
                if (address && address !== accountEmail && !isEmailNoteShopifyPlatformAddress(address)) {
                    return address;
                }
            }
            return '';
        }

        function handleEmailListContextMenu(event) {
            if (isTempEmailGroup || currentMethod === 'cloudflare-admin') {
                return;
            }
            const emailItem = event.target.closest('.email-item[data-email-id]');
            if (!emailItem || !emailItem.parentElement?.contains(event.target)) {
                return;
            }
            if (event.target.closest('.email-checkbox-wrapper, .email-flag-btn, input, button, a')) {
                return;
            }
            event.preventDefault();
            event.stopPropagation();
            const email = findEmailForListAction(
                emailItem.dataset.emailId,
                Number(emailItem.dataset.emailIndex || 0)
            );
            if (!email) {
                showToast('未找到该邮件', 'error');
                return;
            }
            showEditEmailNoteModal(email);
        }

        function showEditEmailNoteModal(email) {
            if (!email || !email.id) {
                showToast('请先选择一封邮件', 'error');
                return;
            }
            const accountEmail = resolveEmailNoteAccountEmail(email);
            if (!accountEmail) {
                showToast('请先选择邮箱账号', 'error');
                return;
            }
            document.getElementById('editEmailNoteAccountEmail').value = accountEmail;
            document.getElementById('editEmailNoteMessageId').value = String(email.id || '');
            document.getElementById('editEmailNoteFolder').value = String(email.folder || currentFolder || 'inbox');
            document.getElementById('editEmailNoteIdMode').value = String(email.id_mode || '');
            const contact = resolveEmailNoteContact(email);
            document.getElementById('editEmailNoteContact').value = contact;
            const contactGroup = document.getElementById('editEmailNoteContactGroup');
            const contactHint = document.getElementById('editEmailNoteContactHint');
            if (contactGroup && contactHint) {
                if (contact) {
                    contactGroup.style.display = '';
                    contactHint.textContent = `保存后会同步到 ${contact} 的所有相关邮件`;
                } else {
                    contactGroup.style.display = 'none';
                    contactHint.textContent = '';
                }
            }
            document.getElementById('editEmailNoteSubject').textContent = String(email.subject || '无主题');
            const input = document.getElementById('editEmailNoteInput');
            if (input) {
                input.value = getEmailNoteText(email);
            }
            showModal('editEmailNoteModal');
            window.setTimeout(() => {
                input?.focus();
                input?.setSelectionRange?.(input.value.length, input.value.length);
            }, 0);
        }

        function hideEditEmailNoteModal() {
            hideModal('editEmailNoteModal');
        }

        async function saveEmailNoteFromModal() {
            const accountEmail = document.getElementById('editEmailNoteAccountEmail')?.value || '';
            const messageId = document.getElementById('editEmailNoteMessageId')?.value || '';
            const folder = document.getElementById('editEmailNoteFolder')?.value || 'inbox';
            const idMode = document.getElementById('editEmailNoteIdMode')?.value || '';
            const note = document.getElementById('editEmailNoteInput')?.value || '';
            const contact = document.getElementById('editEmailNoteContact')?.value || '';
            const saved = await saveEmailNote({
                email: accountEmail,
                messageId,
                folder,
                idMode,
                note,
                contact,
            });
            if (saved != null) {
                hideEditEmailNoteModal();
            }
        }

        async function saveEmailNote({ email, messageId, folder, idMode = '', note = '', contact = '' } = {}) {
            const accountEmail = String(email || '').trim();
            const id = String(messageId || '').trim();
            if (!accountEmail || !id) {
                showToast('缺少邮件信息，无法保存备注', 'error');
                return null;
            }
            const saveBtn = document.getElementById('saveEmailNoteBtn');
            const composeSaveBtn = document.getElementById('composeEmailNoteSaveBtn');
            if (saveBtn) saveBtn.disabled = true;
            if (composeSaveBtn) composeSaveBtn.disabled = true;
            try {
                const response = await fetch('/api/emails/note', {
                    method: 'PUT',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        email: accountEmail,
                        message_id: id,
                        folder: folder || 'inbox',
                        id_mode: idMode || '',
                        contact: String(contact || '').trim(),
                        note: String(note || '').slice(0, EMAIL_NOTE_MAX_LENGTH)
                    })
                });
                const result = await response.json();
                if (!result.success) {
                    handleApiError(result, '备注保存失败');
                    return null;
                }
                const nextNote = String(result.note ?? '');
                applyEmailNoteToCaches(
                    id,
                    folder,
                    idMode,
                    nextNote,
                    accountEmail,
                    result.contact_email || contact
                );
                showToast(nextNote ? '备注已保存' : '备注已清除', 'success');
                return nextNote;
            } catch (error) {
                showToast('备注保存失败', 'error');
                return null;
            } finally {
                if (saveBtn) saveBtn.disabled = false;
                if (composeSaveBtn) composeSaveBtn.disabled = false;
            }
        }

        function emailNoteMatchesItem(item, messageId, folder, idMode, accountEmail) {
            if (!item || String(item.id || '') !== String(messageId || '')) {
                return false;
            }
            const wantFolder = String(folder || '').trim().toLowerCase();
            const itemFolder = String(item.folder || '').trim().toLowerCase();
            if (wantFolder && itemFolder && wantFolder !== itemFolder) {
                return false;
            }
            const wantMode = String(idMode || '').trim().toLowerCase();
            const itemMode = String(item.id_mode || '').trim().toLowerCase();
            if (wantMode && itemMode && wantMode !== itemMode) {
                return false;
            }
            const wantAccount = String(accountEmail || '').trim().toLowerCase();
            const itemAccount = resolveEmailNoteAccountEmail(item).toLowerCase();
            if (wantAccount && itemAccount && wantAccount !== itemAccount) {
                return false;
            }
            return true;
        }

        function emailNoteContactMatchesItem(item, contactEmail, accountEmail) {
            const contact = extractEmailNoteAddress(contactEmail);
            if (!item || !contact) {
                return false;
            }
            const wantAccount = extractEmailNoteAddress(accountEmail);
            const itemAccount = extractEmailNoteAddress(resolveEmailNoteAccountEmail(item));
            if (wantAccount && itemAccount && wantAccount !== itemAccount) {
                return false;
            }
            const itemContact = extractEmailNoteAddress(item.contact_email || item.reply_to);
            if (itemContact) {
                return itemContact === contact;
            }
            const from = extractEmailNoteAddress(item.from || item.sender);
            const to = extractEmailNoteAddress(item.to);
            if (from && /(?:shopify\.com|shopifyemail\.com)$/i.test(from) && to !== contact) {
                return false;
            }
            return from === contact || to === contact;
        }

        function applyEmailNoteToCaches(messageId, folder, idMode, note, accountEmail, contactEmail = '') {
            const nextNote = String(note || '');
            const contact = extractEmailNoteAddress(contactEmail);
            const applyToItem = (item) => {
                const matchedMessage = emailNoteMatchesItem(item, messageId, folder, idMode, accountEmail);
                const matchedContact = emailNoteContactMatchesItem(item, contact, accountEmail);
                if (!matchedMessage && !matchedContact) {
                    return false;
                }
                if (contact) {
                    item.contact_email = contact;
                    item.contact_note = nextNote;
                }
                item.note = nextNote;
                return true;
            };
            const applyToList = (list) => {
                if (!Array.isArray(list)) {
                    return [];
                }
                return list.filter(applyToItem);
            };
            const updated = []
                .concat(applyToList(currentEmails))
                .concat(applyToList(statusFilterOverrideEmails));
            if (emailListCache && typeof emailListCache === 'object') {
                Object.values(emailListCache).forEach(cacheValue => {
                    applyToList(cacheValue?.emails);
                });
            }
            if (currentEmailDetail && applyToItem(currentEmailDetail)) {
                updateEmailNoteDetailDom(
                    nextNote,
                    currentEmailDetail.id,
                    currentEmailDetail.folder,
                    currentEmailDetail.id_mode,
                    accountEmail,
                    contact
                );
            }
            const uniqueUpdated = [];
            const seen = new Set();
            updated.forEach(item => {
                const key = getEmailSelectionKey(item) || String(item?.id || '');
                if (!key || seen.has(key)) {
                    return;
                }
                seen.add(key);
                uniqueUpdated.push(item);
            });
            if (!uniqueUpdated.length) {
                uniqueUpdated.push({
                    id: messageId,
                    folder,
                    id_mode: idMode,
                    account_email: accountEmail,
                    contact_email: contact,
                    note: nextNote
                });
            }
            uniqueUpdated.forEach(updateEmailNoteListDom);
            const composeNote = document.getElementById('composeEmailNote');
            const composeMessageId = document.getElementById('composeMessageId')?.value || '';
            if (composeNote && (
                String(composeMessageId) === String(messageId || '')
                || emailNoteContactMatchesItem(currentEmailDetail, contact, accountEmail)
            )) {
                composeNote.value = nextNote;
            }
        }

        function updateEmailNoteListDom(email) {
            if (!email) {
                return;
            }
            const selectionKey = getEmailSelectionKey(email);
            const item = (selectionKey && findEmailItemBySelectionKey(selectionKey))
                || Array.from(document.querySelectorAll('.email-item[data-email-id]'))
                    .find(node => String(node.dataset.emailId || '') === String(email.id || ''));
            if (!item) {
                return;
            }
            const body = item.querySelector('.email-body');
            if (!body) {
                return;
            }
            let snippet = item.querySelector('.email-note-snippet');
            const text = getEmailNoteText(email);
            if (!text) {
                snippet?.remove();
                return;
            }
            if (!snippet) {
                snippet = document.createElement('div');
                snippet.className = 'email-note-snippet';
                body.appendChild(snippet);
            }
            snippet.title = text;
            snippet.textContent = text;
        }

        function updateEmailNoteDetailDom(note, messageId, folder, idMode, accountEmail, contactEmail = '') {
            if (!currentEmailDetail) {
                return;
            }
            const matchedMessage = emailNoteMatchesItem(currentEmailDetail, messageId, folder, idMode, accountEmail);
            const matchedContact = emailNoteContactMatchesItem(currentEmailDetail, contactEmail, accountEmail);
            if (!matchedMessage && !matchedContact) {
                return;
            }
            const valueEl = document.querySelector('#emailDetail .email-detail-note-value');
            if (!valueEl) {
                return;
            }
            const text = String(note || '').trim();
            valueEl.innerHTML = `
                <span class="${text ? '' : 'email-detail-note-empty'}">${text ? escapeHtml(text) : '暂无备注'}</span>
                <button type="button" class="btn btn-sm btn-secondary" onclick="editCurrentEmailNote()">编辑</button>
            `;
        }

        function editCurrentEmailNote() {
            showEditEmailNoteModal(currentEmailDetail);
        }

        function renderEmailDetailNoteRow(email) {
            const text = getEmailNoteText(email);
            return `
                <div class="email-detail-meta-row email-detail-note-row">
                    <span class="email-detail-meta-label">备注</span>
                    <span class="email-detail-meta-value email-detail-note-value">
                        <span class="${text ? '' : 'email-detail-note-empty'}">${text ? escapeHtml(text) : '暂无备注'}</span>
                        <button type="button" class="btn btn-sm btn-secondary" onclick="editCurrentEmailNote()">编辑</button>
                    </span>
                </div>
            `;
        }

        function getSelectedEmailItems() {
            const selectedKeys = new Set(Array.from(selectedEmailIds).map(id => String(id)));
            if (!selectedKeys.size) {
                return [];
            }

            return currentEmails.filter(email => {
                const selectionKey = getEmailSelectionKey(email);
                return selectedKeys.has(selectionKey) || selectedKeys.has(String(email.id));
            });
        }

        function applyEmailReadState(updatedItems, isRead = true) {
            const updatedKeys = new Set();
            const updatedIds = new Set();
            (updatedItems || []).forEach(item => {
                if (item && typeof item === 'object') {
                    const key = getEmailSelectionKey(item);
                    if (key) {
                        updatedKeys.add(key);
                    }
                    if (item.id != null && (!key || !isAggregatedInboxMode())) {
                        updatedIds.add(String(item.id));
                    }
                    return;
                }
                if (item != null && item !== '') {
                    updatedIds.add(String(item));
                }
            });
            if (!updatedKeys.size && !updatedIds.size) {
                return;
            }

            const matchesUpdated = (email) => {
                const key = getEmailSelectionKey(email);
                return (key && updatedKeys.has(key)) || updatedIds.has(String(email.id));
            };

            const unreadDeltasByAccountId = new Map();
            const countedEmailKeys = new Set();
            const resolveUnreadAccountId = (email) => {
                const directId = Number(email?.account_id);
                if (Number.isFinite(directId) && directId > 0) {
                    return directId;
                }
                const accountEmail = (
                    getEmailAccountAddress(email)
                    || (!isAggregatedInboxMode() ? currentAccount : '')
                ).toLowerCase();
                if (!accountEmail || !accountsCache || typeof accountsCache !== 'object') {
                    return 0;
                }
                for (const list of [currentAccountListSource, ...Object.values(accountsCache)]) {
                    if (!Array.isArray(list)) continue;
                    const matched = list.find(item => String(item?.email || '').toLowerCase() === accountEmail);
                    if (matched?.id != null) {
                        return Number(matched.id) || 0;
                    }
                }
                return 0;
            };
            const trackUnreadDelta = (email) => {
                const folder = String(email?.folder || currentFolder || 'inbox').trim().toLowerCase();
                if (!['inbox', 'junkemail', 'all'].includes(folder)) {
                    return;
                }
                const accountId = resolveUnreadAccountId(email);
                if (!Number.isFinite(accountId) || accountId <= 0) {
                    return;
                }
                const wasUnread = isEmailUnread(email);
                const willBeUnread = isRead === false;
                if (wasUnread === willBeUnread) {
                    return;
                }
                const key = `${accountId}::${getEmailMessageStableKey(email)}`;
                if (countedEmailKeys.has(key)) {
                    return;
                }
                countedEmailKeys.add(key);
                const delta = willBeUnread ? 1 : -1;
                unreadDeltasByAccountId.set(
                    accountId,
                    (unreadDeltasByAccountId.get(accountId) || 0) + delta
                );
            };

            const applyToEmailList = (emails, trackDelta = true) => {
                if (!Array.isArray(emails)) {
                    return;
                }

                emails.forEach(email => {
                    if (matchesUpdated(email)) {
                        if (trackDelta) {
                            trackUnreadDelta(email);
                        }
                        email.is_read = isRead;
                    }
                });
            };

            applyToEmailList(currentEmails);
            applyToEmailList(statusFilterOverrideEmails);
            applyToEmailList(keywordSearchEmails);
            if (
                String(currentEmailStatusFilter || '').trim().toLowerCase() === 'unread'
                && Array.isArray(statusFilterOverrideEmails)
            ) {
                statusFilterOverrideEmails = statusFilterOverrideEmails.filter(staysInUnreadEmailList);
                if (!statusFilterOverrideEmails.length) {
                    statusFilterOverrideEmails = null;
                }
            }
            if (typeof adjustAccountUnreadCount === 'function') {
                unreadDeltasByAccountId.forEach((delta, accountId) => {
                    adjustAccountUnreadCount(accountId, delta);
                });
            }

            const cachePrefixes = new Set([`${currentAccount || ''}_`]);
            if (isAggregatedInboxMode()) {
                cachePrefixes.add(`${getAggregatedInboxCacheAccountKey()}_`);
            }
            Object.entries(emailListCache).forEach(([cacheKey, cacheValue]) => {
                if (![...cachePrefixes].some(prefix => cacheKey.startsWith(prefix))) {
                    return;
                }
                applyToEmailList(cacheValue?.emails, false);
            });

            if (currentEmailDetail && (
                updatedKeys.has(getEmailSelectionKey(currentEmailDetail))
                || updatedIds.has(String(currentEmailDetail.id))
            )) {
                currentEmailDetail.is_read = isRead;
            }
        }

        function groupEmailActionItemsByAccount(items) {
            const groups = new Map();
            (items || []).forEach(item => {
                if (!item?.id) {
                    return;
                }
                const accountEmail = getEmailAccountAddress(item) || (!isAggregatedInboxMode() ? currentAccount : '');
                if (!accountEmail) {
                    return;
                }
                if (!groups.has(accountEmail)) {
                    groups.set(accountEmail, []);
                }
                groups.get(accountEmail).push({
                    id: String(item.id),
                    folder: String(item.folder || currentFolder || 'inbox'),
                    id_mode: String(item.id_mode || ''),
                    from: String(item.from || item.sender || '').trim(),
                    account_id: item.account_id,
                    account_email: accountEmail
                });
            });
            return groups;
        }

        async function requestMarkEmailsAsRead(items, { silent = false, isRead = true, keepInUnreadList = false } = {}) {
            const targetIsRead = isRead !== false;
            const actionLabel = targetIsRead ? '已读' : '未读';
            const groupedItems = groupEmailActionItemsByAccount(items);
            const normalizedItems = [];
            groupedItems.forEach(accountItems => {
                accountItems.forEach(item => {
                    const pendingKey = getEmailSelectionKey(item);
                    if (pendingKey && pendingReadEmailIds.has(pendingKey)) {
                        return;
                    }
                    if (!pendingKey && pendingReadEmailIds.has(item.id)) {
                        return;
                    }
                    normalizedItems.push(item);
                });
            });

            if (!normalizedItems.length) {
                return {
                    success: true,
                    success_count: 0,
                    failed_count: 0,
                    updated_ids: [],
                    errors: []
                };
            }

            normalizedItems.forEach(item => {
                const pendingKey = getEmailSelectionKey(item) || String(item.id);
                pendingReadEmailIds.add(pendingKey);
                if (targetIsRead && keepInUnreadList && currentEmailStatusFilter === 'unread') {
                    openedUnreadEmailKeys.add(pendingKey);
                } else {
                    openedUnreadEmailKeys.delete(pendingKey);
                }
            });
            applyEmailReadState(normalizedItems, targetIsRead);
            renderEmailList(currentEmails);

            try {
                const requestGroups = groupEmailActionItemsByAccount(normalizedItems);
                const results = await Promise.all(
                    Array.from(requestGroups.entries()).map(async ([accountEmail, accountItems]) => {
                        const response = await fetch('/api/emails/mark-read', {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({
                                email: accountEmail,
                                method: getRemoteMailboxMethodFallback(),
                                folder: currentFolder,
                                is_read: targetIsRead,
                                items: accountItems.map(item => ({
                                    id: item.id,
                                    folder: item.folder,
                                    id_mode: item.id_mode
                                }))
                            })
                        });
                        const result = await response.json();
                        const updatedIds = Array.isArray(result.updated_ids) ? result.updated_ids : [];
                        const updatedItems = accountItems
                            .filter(item => updatedIds.includes(item.id) || updatedIds.includes(String(item.id)))
                            .map(item => ({
                                ...item,
                                account_email: accountEmail
                            }));
                        if (!updatedItems.length && updatedIds.length) {
                            updatedIds.forEach(id => {
                                updatedItems.push({
                                    id: String(id),
                                    account_email: accountEmail,
                                    folder: currentFolder || 'inbox',
                                    id_mode: ''
                                });
                            });
                        }
                        return {
                            ...result,
                            updated_items: updatedItems
                        };
                    })
                );

                const combined = {
                    success: results.every(result => result.success !== false || (result.success_count || 0) > 0),
                    success_count: results.reduce((sum, result) => sum + (Number(result.success_count) || 0), 0),
                    failed_count: results.reduce((sum, result) => sum + (Number(result.failed_count) || 0), 0),
                    updated_ids: results.flatMap(result => result.updated_ids || []),
                    updated_items: results.flatMap(result => result.updated_items || []),
                    errors: results.flatMap(result => result.errors || [])
                };

                if (!silent) {
                    if (combined.success_count > 0 && combined.failed_count === 0) {
                        showToast(`已将 ${combined.success_count} 封邮件设为${actionLabel}`);
                    } else if (combined.success_count > 0) {
                        showToast(`已设为${actionLabel} ${combined.success_count} 封，失败 ${combined.failed_count} 封`, 'warning');
                    } else {
                        handleApiError(results[0] || combined, `设为${actionLabel}失败`);
                    }
                }

                if (combined.failed_count > 0 && combined.errors.length > 0) {
                    console.warn('Mark read errors:', combined.errors);
                }

                return combined;
            } catch (error) {
                if (!silent) {
                    showToast(`远程同步${actionLabel}失败，本地已更新`, 'warning');
                }
                return {
                    success: false,
                    success_count: 0,
                    failed_count: normalizedItems.length,
                    updated_ids: [],
                    errors: [error]
                };
            } finally {
                normalizedItems.forEach(item => {
                    const pendingKey = getEmailSelectionKey(item) || String(item.id);
                    pendingReadEmailIds.delete(pendingKey);
                });
            }
        }

        async function requestMarkEmailsFlag(items, flagged = true, { silent = false } = {}) {
            const targetFlagged = flagged !== false;
            const actionLabel = targetFlagged ? 'Flag' : '取消 Flag';
            const normalizedItems = [];
            groupEmailActionItemsByAccount(items).forEach(accountItems => {
                accountItems.forEach(item => {
                    if (item?.id) {
                        normalizedItems.push(item);
                    }
                });
            });

            if (!normalizedItems.length) {
                return {
                    success: true,
                    success_count: 0,
                    failed_count: 0,
                    updated_ids: [],
                    errors: []
                };
            }

            try {
                const requestGroups = groupEmailActionItemsByAccount(normalizedItems);
                const results = await Promise.all(
                    Array.from(requestGroups.entries()).map(async ([accountEmail, accountItems]) => {
                        const response = await fetch('/api/emails/mark-flag', {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({
                                email: accountEmail,
                                method: getRemoteMailboxMethodFallback(),
                                folder: currentFolder,
                                flagged: targetFlagged,
                                items: accountItems.map(item => ({
                                    id: item.id,
                                    folder: item.folder || currentFolder || 'inbox',
                                    id_mode: item.id_mode || ''
                                }))
                            })
                        });
                        const result = await response.json();
                        const updatedIds = Array.isArray(result.updated_ids) ? result.updated_ids.map(String) : [];
                        const updatedItems = accountItems
                            .filter(item => updatedIds.includes(String(item.id)))
                            .map(item => ({
                                ...item,
                                account_email: accountEmail
                            }));
                        if (!updatedItems.length && updatedIds.length) {
                            updatedIds.forEach(id => {
                                updatedItems.push({
                                    id: String(id),
                                    account_email: accountEmail,
                                    folder: currentFolder || 'inbox',
                                    id_mode: ''
                                });
                            });
                        }
                        return {
                            ...result,
                            updated_items: updatedItems
                        };
                    })
                );

                const combined = {
                    success: results.every(result => result.success !== false || (result.success_count || 0) > 0),
                    success_count: results.reduce((sum, result) => sum + (Number(result.success_count) || 0), 0),
                    failed_count: results.reduce((sum, result) => sum + (Number(result.failed_count) || 0), 0),
                    updated_ids: results.flatMap(result => result.updated_ids || []),
                    updated_items: results.flatMap(result => result.updated_items || []),
                    errors: results.flatMap(result => result.errors || [])
                };

                if (combined.updated_items.length > 0) {
                    applyEmailFlagState(combined.updated_items, targetFlagged);
                    renderEmailList(currentEmails);
                }

                if (!silent) {
                    if (combined.success_count > 0 && combined.failed_count === 0) {
                        showToast(targetFlagged
                            ? `已标记 ${combined.success_count} 封 Flag`
                            : `已取消 ${combined.success_count} 封 Flag`);
                    } else if (combined.success_count > 0) {
                        showToast(`${actionLabel}成功 ${combined.success_count} 封，失败 ${combined.failed_count} 封`, 'warning');
                    } else {
                        handleApiError(results[0] || combined, `${actionLabel}失败`);
                    }
                }

                return combined;
            } catch (error) {
                if (!silent) {
                    showToast(`${actionLabel}失败，请检查网络后重试`, 'error');
                }
                return {
                    success: false,
                    success_count: 0,
                    failed_count: normalizedItems.length,
                    updated_ids: [],
                    errors: [error]
                };
            }
        }

        function applyEmailFlagState(updatedItems, isFlagged = true) {
            const updatedKeys = new Set();
            const updatedIds = new Set();
            (updatedItems || []).forEach(item => {
                if (item && typeof item === 'object') {
                    const key = getEmailSelectionKey(item);
                    if (key) {
                        updatedKeys.add(key);
                    }
                    if (item.id != null) {
                        updatedIds.add(String(item.id));
                    }
                    return;
                }
                if (item != null && item !== '') {
                    updatedIds.add(String(item));
                }
            });
            if (!updatedKeys.size && !updatedIds.size) {
                return;
            }

            const matchesUpdated = (email) => {
                const key = getEmailSelectionKey(email);
                return (key && updatedKeys.has(key)) || updatedIds.has(String(email.id));
            };

            const applyToEmailList = (emails) => {
                if (!Array.isArray(emails)) {
                    return;
                }
                emails.forEach(email => {
                    if (matchesUpdated(email)) {
                        email.is_flagged = isFlagged;
                    }
                });
            };

            applyToEmailList(currentEmails);

            const cachePrefixes = new Set([`${currentAccount || ''}_`]);
            if (isAggregatedInboxMode()) {
                cachePrefixes.add(`${getAggregatedInboxCacheAccountKey()}_`);
            }
            Object.entries(emailListCache).forEach(([cacheKey, cacheValue]) => {
                if (![...cachePrefixes].some(prefix => cacheKey.startsWith(prefix))) {
                    return;
                }
                applyToEmailList(cacheValue?.emails);
            });

            if (currentEmailDetail && (
                updatedKeys.has(getEmailSelectionKey(currentEmailDetail))
                || updatedIds.has(String(currentEmailDetail.id))
            )) {
                currentEmailDetail.is_flagged = isFlagged;
            }
        }

        async function toggleEmailFlag(emailItem) {
            if (!emailItem?.id || isTempEmailGroup) {
                return;
            }
            const accountEmail = getEmailAccountAddress(emailItem) || (!isAggregatedInboxMode() ? currentAccount : '');
            if (!accountEmail) {
                showToast('无法确定邮件所属账号', 'error');
                return;
            }

            const nextFlagged = !isEmailFlagged(emailItem);
            await requestMarkEmailsFlag([{
                id: String(emailItem.id),
                folder: emailItem.folder || currentFolder || 'inbox',
                id_mode: emailItem.id_mode || '',
                account_email: accountEmail
            }], nextFlagged);
        }

        function toggleEmailSelection(emailId, emailItem = null) {
            const selectionKey = String(emailId || '');
            if (!selectionKey) {
                return;
            }
            setEmailSelectionState(selectionKey, !selectedEmailIds.has(selectionKey), emailItem);
        }

        function resetEmailBatchActionButtons() {
            const configs = [
                { id: 'batchMarkReadBtn', label: '已读', title: '设为已读' },
                { id: 'batchMarkUnreadBtn', label: '未读', title: '设为未读' },
                { id: 'batchMarkFlagBtn', label: 'Flag', title: '标记 Flag' },
                { id: 'batchUnmarkFlagBtn', label: '取消', title: '取消 Flag' },
                { id: 'batchMoveTrustBtn', label: '移到收件箱并信任', title: '移到收件箱并信任发件人' },
            ];
            configs.forEach(({ id, label, title }) => {
                const btn = document.getElementById(id);
                if (!btn) {
                    return;
                }
                btn.disabled = false;
                btn.dataset.loading = 'false';
                btn.textContent = label;
                btn.title = title;
            });
        }

        function isJunkEmailItem(email) {
            return String(email?.folder || '').trim().toLowerCase() === 'junkemail';
        }

        function measureEmailListIntrinsicHeight(list) {
            const snapshot = {
                flex: list.style.flex,
                height: list.style.height,
                minHeight: list.style.minHeight,
                overflowY: list.style.overflowY
            };
            list.style.overflowY = 'visible';
            list.style.flex = 'none';
            list.style.height = 'auto';
            list.style.minHeight = '0';
            const height = list.scrollHeight;
            list.style.flex = snapshot.flex;
            list.style.height = snapshot.height;
            list.style.minHeight = snapshot.minHeight;
            list.style.overflowY = snapshot.overflowY;
            return height;
        }

        // 批量底栏是浮层。只有最后一封确实会被挡住时才加底部留白，
        // 否则留白会把本来放得下的未读列表撑出一条用不到的滚动条。
        function syncEmailListScrollLayout() {
            const list = document.getElementById('emailList');
            if (!list) {
                return;
            }

            const panel = document.getElementById('emailListPanel');
            const bar = document.getElementById('emailBatchActionBar');
            const toolbarActive = Boolean(
                panel?.classList.contains('batch-toolbar-active')
                && bar
                && bar.style.display !== 'none'
            );
            const basePadding = 16;
            const scrollTop = list.scrollTop;

            list.style.overflowY = 'hidden';
            list.style.paddingBottom = toolbarActive ? `${basePadding}px` : '';

            const viewport = list.clientHeight;
            if (!viewport) {
                list.style.overflowY = '';
                if (scrollTop) {
                    list.scrollTop = scrollTop;
                }
                return;
            }

            const intrinsic = measureEmailListIntrinsicHeight(list);
            let contentHeight = intrinsic;
            if (toolbarActive) {
                const bottomOffset = parseFloat(window.getComputedStyle(bar).bottom) || 12;
                const overlay = Math.ceil(bar.offsetHeight + bottomOffset + 8);
                const covered = intrinsic - (viewport - overlay);
                const paddingBottom = covered > basePadding + 8
                    ? Math.max(basePadding, overlay)
                    : basePadding;
                list.style.paddingBottom = `${paddingBottom}px`;
                contentHeight = intrinsic + (paddingBottom - basePadding);
            }

            const needsScroll = contentHeight > viewport + 2;
            list.style.overflowY = needsScroll ? 'auto' : 'hidden';
            if (needsScroll && scrollTop) {
                list.scrollTop = scrollTop;
            }
        }

        let emailListScrollLayoutFrame = 0;
        window.addEventListener('resize', () => {
            if (emailListScrollLayoutFrame) {
                return;
            }
            emailListScrollLayoutFrame = window.requestAnimationFrame(() => {
                emailListScrollLayoutFrame = 0;
                syncEmailListScrollLayout();
            });
        });

        function updateEmailBatchActionBar() {
            const bar = document.getElementById('emailBatchActionBar');
            const selectAllBtn = document.getElementById('emailSelectAllBtn');
            const markReadBtn = document.getElementById('batchMarkReadBtn');
            const markUnreadBtn = document.getElementById('batchMarkUnreadBtn');
            const markFlagBtn = document.getElementById('batchMarkFlagBtn');
            const unmarkFlagBtn = document.getElementById('batchUnmarkFlagBtn');
            const moveTrustBtn = document.getElementById('batchMoveTrustBtn');
            const panel = document.getElementById('emailListPanel');
            const selectedEmails = getSelectedEmailItems();
            const unreadSelectedCount = selectedEmails.filter(email => isEmailUnread(email)).length;
            const readSelectedCount = selectedEmails.filter(email => !isEmailUnread(email)).length;
            const unflaggedSelectedCount = selectedEmails.filter(email => !isEmailFlagged(email)).length;
            const flaggedSelectedCount = selectedEmails.filter(email => isEmailFlagged(email)).length;
            const junkSelectedCount = selectedEmails.filter(email => isJunkEmailItem(email)).length;
            if (isTempEmailGroup) {
                bar.style.display = 'none';
                panel?.classList.remove('batch-toolbar-active');
                resetEmailBatchActionButtons();
                syncEmailListScrollLayout();
                return;
            }
            if (selectedEmailIds.size > 0) {
                bar.style.display = 'flex';
                panel?.classList.add('batch-toolbar-active');
                document.getElementById('emailSelectedCount').textContent = `已选 ${selectedEmailIds.size} 项`;
                if (selectAllBtn) {
                    const visibleEmails = getVisibleEmailsForCurrentFilter(currentEmails);
                    const visibleKeys = visibleEmails
                        .map(email => getEmailSelectionKey(email))
                        .filter(Boolean);
                    const allVisibleSelected = visibleKeys.length > 0
                        && visibleKeys.every(key => selectedEmailIds.has(key));
                    selectAllBtn.textContent = allVisibleSelected ? '取消全选' : '全选';
                }
                if (markReadBtn) {
                    const isMarking = markReadBtn.dataset.loading === 'true';
                    markReadBtn.disabled = unreadSelectedCount === 0 || isMarking;
                    markReadBtn.title = unreadSelectedCount === 0 ? '所选邮件已全部为已读' : '设为已读';
                    if (!isMarking) {
                        markReadBtn.textContent = unreadSelectedCount > 0
                            ? `已读${unreadSelectedCount !== selectedEmails.length ? ` (${unreadSelectedCount})` : ''}`
                            : '已读';
                    }
                }
                if (markUnreadBtn) {
                    const isMarking = markUnreadBtn.dataset.loading === 'true';
                    markUnreadBtn.disabled = readSelectedCount === 0 || isMarking;
                    markUnreadBtn.title = readSelectedCount === 0 ? '所选邮件已全部为未读' : '设为未读';
                    if (!isMarking) {
                        markUnreadBtn.textContent = readSelectedCount > 0
                            ? `未读${readSelectedCount !== selectedEmails.length ? ` (${readSelectedCount})` : ''}`
                            : '未读';
                    }
                }
                if (markFlagBtn) {
                    const isMarking = markFlagBtn.dataset.loading === 'true';
                    markFlagBtn.disabled = unflaggedSelectedCount === 0 || isMarking;
                    markFlagBtn.title = unflaggedSelectedCount === 0 ? '所选邮件已全部标记 Flag' : '标记 Flag';
                    if (!isMarking) {
                        markFlagBtn.textContent = unflaggedSelectedCount > 0
                            ? `Flag${unflaggedSelectedCount !== selectedEmails.length ? ` (${unflaggedSelectedCount})` : ''}`
                            : 'Flag';
                    }
                }
                if (unmarkFlagBtn) {
                    const isMarking = unmarkFlagBtn.dataset.loading === 'true';
                    unmarkFlagBtn.disabled = flaggedSelectedCount === 0 || isMarking;
                    unmarkFlagBtn.title = flaggedSelectedCount === 0 ? '所选邮件均未标记 Flag' : '取消 Flag';
                    if (!isMarking) {
                        unmarkFlagBtn.textContent = flaggedSelectedCount > 0
                            ? `取消${flaggedSelectedCount !== selectedEmails.length ? ` (${flaggedSelectedCount})` : ''}`
                            : '取消';
                    }
                }
                if (moveTrustBtn) {
                    const isMoving = moveTrustBtn.dataset.loading === 'true';
                    moveTrustBtn.style.display = junkSelectedCount > 0 ? 'inline-flex' : 'none';
                    moveTrustBtn.disabled = junkSelectedCount === 0 || isMoving;
                    moveTrustBtn.title = junkSelectedCount > 0
                        ? '移到收件箱并信任发件人'
                        : '仅垃圾邮件可用';
                    if (!isMoving) {
                        moveTrustBtn.textContent = junkSelectedCount > 0
                            ? `移到收件箱并信任${junkSelectedCount !== selectedEmails.length ? ` (${junkSelectedCount})` : ''}`
                            : '移到收件箱并信任';
                    }
                }
            } else {
                bar.style.display = 'none';
                panel?.classList.remove('batch-toolbar-active');
                resetEmailBatchActionButtons();
                if (moveTrustBtn) {
                    moveTrustBtn.style.display = 'none';
                }
            }
            syncEmailListScrollLayout();
        }

        function toggleSelectAllEmails() {
            const visibleEmails = getVisibleEmailsForCurrentFilter(currentEmails);
            if (!visibleEmails.length) return;

            const visibleKeys = visibleEmails
                .map(email => getEmailSelectionKey(email))
                .filter(Boolean);
            if (!visibleKeys.length) return;

            const allVisibleSelected = visibleKeys.every(key => selectedEmailIds.has(key));
            if (allVisibleSelected) {
                visibleKeys.forEach(key => selectedEmailIds.delete(key));
            } else {
                visibleKeys.forEach(key => selectedEmailIds.add(key));
            }
            renderEmailList(currentEmails);
        }

        function clearEmailSelection() {
            if (selectedEmailIds.size === 0) return;
            selectedEmailIds.clear();
            renderEmailList(currentEmails);
        }

        function buildSelectedEmailActionItems(predicate = () => true) {
            return getSelectedEmailItems()
                .filter(predicate)
                .map(email => ({
                    id: email.id,
                    folder: email.folder || currentFolder || 'inbox',
                    id_mode: email.id_mode || '',
                    account_id: email.account_id,
                    account_email: getEmailAccountAddress(email)
                }));
        }

        async function markSelectedEmailsAsRead() {
            const btn = document.getElementById('batchMarkReadBtn');
            if (!btn || btn.disabled) return;

            const unreadItems = buildSelectedEmailActionItems(email => isEmailUnread(email));
            if (!unreadItems.length) {
                showToast('所选邮件已全部为已读');
                return;
            }

            btn.disabled = true;
            btn.dataset.loading = 'true';
            btn.textContent = '设置中...';

            try {
                await requestMarkEmailsAsRead(unreadItems, { isRead: true });
            } finally {
                btn.dataset.loading = 'false';
                updateEmailBatchActionBar();
            }
        }

        async function markSelectedEmailsAsUnread() {
            const btn = document.getElementById('batchMarkUnreadBtn');
            if (!btn || btn.disabled) return;

            const readItems = buildSelectedEmailActionItems(email => !isEmailUnread(email));
            if (!readItems.length) {
                showToast('所选邮件已全部为未读');
                return;
            }

            btn.disabled = true;
            btn.dataset.loading = 'true';
            btn.textContent = '设置中...';

            try {
                await requestMarkEmailsAsRead(readItems, { isRead: false });
            } finally {
                btn.dataset.loading = 'false';
                updateEmailBatchActionBar();
            }
        }

        async function markSelectedEmailsFlag(flagged = true) {
            const targetFlagged = flagged !== false;
            const btn = document.getElementById(targetFlagged ? 'batchMarkFlagBtn' : 'batchUnmarkFlagBtn');
            if (!btn || btn.disabled) return;

            const items = buildSelectedEmailActionItems(email => (
                targetFlagged ? !isEmailFlagged(email) : isEmailFlagged(email)
            ));
            if (!items.length) {
                showToast(targetFlagged ? '所选邮件已全部标记 Flag' : '所选邮件均未标记 Flag');
                return;
            }

            btn.disabled = true;
            btn.dataset.loading = 'true';
            btn.textContent = '设置中...';

            try {
                await requestMarkEmailsFlag(items, targetFlagged);
            } finally {
                btn.dataset.loading = 'false';
                updateEmailBatchActionBar();
            }
        }

        function buildEmailDeleteItems(sourceItems) {
            return (sourceItems || [])
                .map(item => {
                    if (!item) {
                        return null;
                    }
                    if (typeof item !== 'object') {
                        const messageId = String(item || '').trim();
                        if (!messageId) {
                            return null;
                        }
                        return {
                            id: messageId,
                            folder: currentFolder || 'inbox',
                            id_mode: '',
                            account_email: isAggregatedInboxMode() ? '' : currentAccount
                        };
                    }
                    const messageId = String(item.id || item.message_id || '').trim();
                    if (!messageId) {
                        return null;
                    }
                    return {
                        id: messageId,
                        folder: String(item.folder || currentFolder || 'inbox'),
                        id_mode: String(item.id_mode || item.idMode || '').trim(),
                        account_id: item.account_id,
                        account_email: getEmailAccountAddress(item) || (!isAggregatedInboxMode() ? currentAccount : '')
                    };
                })
                .filter(Boolean);
        }

        async function confirmBatchDeleteEmails() {
            if (selectedEmailIds.size === 0) return;

            if (!(await showConfirmModal(`确定要永久删除选中的 ${selectedEmailIds.size} 封邮件吗？此操作不可恢复！`, { title: '批量删除邮件', confirmText: '确认删除' }))) {
                return;
            }

            await deleteEmails(getSelectedEmailItems());
        }

        async function confirmMoveSelectedJunkToInboxAndTrust() {
            const junkItems = getSelectedEmailItems().filter(email => isJunkEmailItem(email));
            if (!junkItems.length) {
                showToast('请先选择垃圾邮件', 'error');
                return;
            }

            const confirmed = await showConfirmModal(
                `将选中的 ${junkItems.length} 封垃圾邮件移到收件箱，并把发件人加入该邮箱账号的信任列表？`,
                { title: '移到收件箱并信任', confirmText: '确认移动' }
            );
            if (!confirmed) {
                return;
            }

            await moveJunkEmailsToInboxAndTrust(junkItems);
        }

        async function moveJunkEmailsToInboxAndTrust(sourceItems) {
            const items = (sourceItems || [])
                .filter(item => item && item.id && isJunkEmailItem(item))
                .map(item => ({
                    id: String(item.id),
                    folder: 'junkemail',
                    id_mode: String(item.id_mode || item.idMode || '').trim(),
                    from: String(item.from || item.sender || '').trim(),
                    account_id: item.account_id,
                    account_email: getEmailAccountAddress(item) || (!isAggregatedInboxMode() ? currentAccount : '')
                }))
                .filter(item => item.id && item.account_email);

            if (!items.length) {
                showToast('没有可移动的垃圾邮件', 'error');
                return;
            }

            const btn = document.getElementById('batchMoveTrustBtn');
            if (btn) {
                btn.disabled = true;
                btn.dataset.loading = 'true';
                btn.textContent = '处理中...';
            }

            showToast('正在移到收件箱并写入信任列表...', 'info');

            try {
                const requestGroups = groupEmailActionItemsByAccount(items);
                if (!requestGroups.size) {
                    showToast('操作失败: 缺少账号信息', 'error');
                    return;
                }

                const results = await Promise.all(
                    Array.from(requestGroups.entries()).map(async ([accountEmail, accountItems]) => {
                        const response = await fetch('/api/emails/move-to-inbox-and-trust', {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({
                                email: accountEmail,
                                method: getRemoteMailboxMethodFallback(),
                                folder: 'junkemail',
                                items: accountItems.map(item => ({
                                    id: item.id,
                                    folder: item.folder,
                                    id_mode: item.id_mode,
                                    from: item.from
                                }))
                            })
                        });
                        const result = await response.json();
                        const movedIdList = Array.isArray(result.moved_ids) && result.moved_ids.length
                            ? result.moved_ids
                            : (Array.isArray(result.updated_ids) ? result.updated_ids : []);
                        const movedItems = accountItems.filter(item =>
                            movedIdList.map(String).includes(String(item.id))
                            || (result.success && !movedIdList.length)
                        ).map(item => ({
                            ...item,
                            account_email: accountEmail
                        }));
                        return {
                            ...result,
                            moved_items: movedItems,
                            moved_ids: movedItems.map(item => item.id),
                            trusted_senders: Array.isArray(result.trusted_senders) ? result.trusted_senders : [],
                            trusted_count: Number(result.trusted_count) || 0
                        };
                    })
                );

                const movedItems = results.flatMap(result => result.moved_items || []);
                const movedIds = new Set(movedItems.map(item => String(item.id)));
                const successCount = results.reduce(
                    (sum, result) => sum + (Number(result.success_count) || (result.moved_items || []).length),
                    0
                );
                const failedCount = results.reduce((sum, result) => sum + (Number(result.failed_count) || 0), 0);
                const trustedCount = results.reduce((sum, result) => sum + (Number(result.trusted_count) || 0), 0);
                const anySuccess = movedItems.length > 0 || results.some(result => result.success);

                if (anySuccess) {
                    if (failedCount === 0) {
                        showToast(`已移动 ${successCount || movedItems.length} 封，信任发件人 ${trustedCount} 个`);
                    } else if (movedItems.length > 0) {
                        showToast(`已移动 ${movedItems.length} 封，失败 ${failedCount} 封，信任 ${trustedCount} 个`, 'warning');
                    }

                    currentEmails = currentEmails.filter(email => {
                        const key = getEmailSelectionKey(email);
                        return !movedItems.some(item => getEmailSelectionKey(item) === key)
                            && !movedIds.has(String(email.id));
                    });
                    removeDeletedEmailsFromCachedLists(movedItems);
                    const accountsToInvalidate = new Set(
                        movedItems.map(item => getEmailAccountAddress(item) || item.account_email).filter(Boolean)
                    );
                    accountsToInvalidate.forEach(accountEmail => {
                        if (typeof invalidateEmailListCache === 'function') {
                            invalidateEmailListCache(accountEmail, 'inbox');
                            invalidateEmailListCache(accountEmail, 'junkemail');
                            invalidateEmailListCache(accountEmail, 'all');
                        }
                    });
                    if (isAggregatedInboxMode() && typeof invalidateEmailListCache === 'function') {
                        invalidateEmailListCache(getAggregatedInboxCacheAccountKey(), 'inbox');
                        invalidateEmailListCache(getAggregatedInboxCacheAccountKey(), 'junkemail');
                        invalidateEmailListCache(getAggregatedInboxCacheAccountKey(), 'all');
                    }

                    const cacheAccountKey = isAggregatedInboxMode()
                        ? getAggregatedInboxCacheAccountKey()
                        : currentAccount;
                    const cache = cacheAccountKey
                        ? emailListCache[`${cacheAccountKey}_${currentFolder}`]
                        : null;
                    if (cache && typeof cache.local_retention_count === 'number') {
                        setEmailTotalCount(cache.local_retention_count, { merge: false });
                    } else {
                        setEmailTotalCount(currentEmails.length, { merge: false });
                    }
                    selectedEmailIds.clear();
                    const currentSelectionKey = currentEmailDetail
                        ? getEmailSelectionKey(currentEmailDetail)
                        : '';
                    if (currentEmailId && (
                        movedItems.some(item => getEmailSelectionKey(item) === currentSelectionKey)
                        || movedIds.has(String(currentEmailId))
                    )) {
                        currentEmailId = null;
                    }

                    renderEmailList(currentEmails);

                    if (currentEmailDetail && (
                        movedItems.some(item => getEmailSelectionKey(item) === getEmailSelectionKey(currentEmailDetail))
                        || movedIds.has(String(currentEmailDetail.id))
                    )) {
                        currentEmailId = null;
                        currentEmailDetail = null;
                        document.getElementById('emailDetail').innerHTML = `
                            <div class="empty-state">
                                <div class="empty-state-icon">📨</div>
                                <div class="empty-state-text">邮件已移到收件箱</div>
                            </div>
                        `;
                        document.getElementById('emailDetailToolbar').style.display = 'none';
                        resetEmailTranslateUi();
                    }

                    if (failedCount > 0) {
                        console.warn('Move-to-inbox errors:', results.flatMap(result => result.errors || []));
                    }
                } else {
                    const firstError = results[0] || {};
                    const errorMessage = firstError.error && firstError.error.message
                        ? firstError.error.message
                        : (firstError.error || '未知错误');
                    showToast(`操作失败: ${errorMessage}`, 'error');
                }
            } catch (error) {
                console.error('moveJunkEmailsToInboxAndTrust failed:', error);
                showToast(`操作失败: ${error.message || error}`, 'error');
            } finally {
                if (btn) {
                    btn.dataset.loading = 'false';
                }
                updateEmailBatchActionBar();
            }
        }

        async function confirmDeleteCurrentEmail() {
            if (isTempEmailGroup) return;
            if (!currentEmailDetail || !currentEmailDetail.id) return;

            if (!(await showConfirmModal('确定要永久删除这封邮件吗？此操作不可恢复！', { title: '删除邮件', confirmText: '确认删除' }))) {
                return;
            }

            await deleteEmails([currentEmailDetail]);
        }

        function removeDeletedEmailsFromCachedLists(deletedItems, account = currentAccount) {
            const deletedKeys = new Set();
            const deletedIds = new Set();
            (deletedItems || []).forEach(item => {
                if (item && typeof item === 'object') {
                    const key = getEmailSelectionKey(item);
                    if (key) {
                        deletedKeys.add(key);
                    }
                    if (item.id != null) {
                        deletedIds.add(String(item.id));
                    }
                    return;
                }
                if (item != null && item !== '') {
                    deletedIds.add(String(item));
                }
            });
            if (!deletedKeys.size && !deletedIds.size) {
                return;
            }

            const matchesDeleted = (email) => {
                const key = getEmailSelectionKey(email);
                return (key && deletedKeys.has(key)) || deletedIds.has(String(email.id));
            };

            const cachePrefixes = new Set([`${account || ''}_`]);
            if (isAggregatedInboxMode()) {
                cachePrefixes.add(`${getAggregatedInboxCacheAccountKey()}_`);
            }
            Object.entries(emailListCache).forEach(([cacheKey, cacheValue]) => {
                if (![...cachePrefixes].some(prefix => cacheKey.startsWith(prefix)) || !Array.isArray(cacheValue?.emails)) {
                    return;
                }
                const beforeCount = cacheValue.emails.length;
                cacheValue.emails = cacheValue.emails.filter(email => !matchesDeleted(email));
                const removedCount = beforeCount - cacheValue.emails.length;
                cacheValue.skip = isAggregatedInboxMode()
                    ? cacheValue.skip
                    : cacheValue.emails.length;
                if (typeof cacheValue.local_retention_count === 'number') {
                    cacheValue.local_retention_count = Math.max(0, cacheValue.local_retention_count - removedCount);
                }
            });
        }

        async function deleteEmails(sourceItems) {
            const items = buildEmailDeleteItems(sourceItems);
            if (!items.length) {
                return;
            }

            showToast('正在删除...', 'info');

            try {
                const requestGroups = groupEmailActionItemsByAccount(items);
                if (!requestGroups.size) {
                    showToast('删除失败: 缺少账号信息', 'error');
                    return;
                }

                const results = await Promise.all(
                    Array.from(requestGroups.entries()).map(async ([accountEmail, accountItems]) => {
                        const response = await fetch('/api/emails/delete', {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({
                                email: accountEmail,
                                method: getRemoteMailboxMethodFallback(),
                                folder: currentFolder,
                                items: accountItems.map(item => ({
                                    id: item.id,
                                    folder: item.folder,
                                    id_mode: item.id_mode
                                }))
                            })
                        });
                        const result = await response.json();
                        const deletedIdList = Array.isArray(result.deleted_ids) && result.deleted_ids.length
                            ? result.deleted_ids
                            : (Array.isArray(result.updated_ids) ? result.updated_ids : []);
                        const deletedItems = accountItems.filter(item =>
                            deletedIdList.map(String).includes(String(item.id))
                            || (result.success && !deletedIdList.length)
                        ).map(item => ({
                            ...item,
                            account_email: accountEmail
                        }));
                        return {
                            ...result,
                            deleted_items: deletedItems,
                            deleted_ids: deletedItems.map(item => item.id)
                        };
                    })
                );

                const deletedItems = results.flatMap(result => result.deleted_items || []);
                const deletedIds = new Set(deletedItems.map(item => String(item.id)));
                const successCount = results.reduce(
                    (sum, result) => sum + (Number(result.success_count) || (result.deleted_items || []).length),
                    0
                );
                const failedCount = results.reduce((sum, result) => sum + (Number(result.failed_count) || 0), 0);
                const anySuccess = deletedItems.length > 0 || results.some(result => result.success);

                if (anySuccess) {
                    if (failedCount === 0) {
                        showToast(`成功删除 ${successCount || deletedItems.length} 封邮件`);
                    } else if (deletedItems.length > 0) {
                        showToast(`已删除 ${deletedItems.length} 封，失败 ${failedCount} 封`, 'warning');
                    }

                    currentEmails = currentEmails.filter(email => {
                        const key = getEmailSelectionKey(email);
                        return !deletedItems.some(item => getEmailSelectionKey(item) === key)
                            && !deletedIds.has(String(email.id));
                    });
                    removeDeletedEmailsFromCachedLists(deletedItems);
                    const cacheAccountKey = isAggregatedInboxMode()
                        ? getAggregatedInboxCacheAccountKey()
                        : currentAccount;
                    const cache = cacheAccountKey
                        ? emailListCache[`${cacheAccountKey}_${currentFolder}`]
                        : null;
                    if (cache && typeof cache.local_retention_count === 'number') {
                        setEmailTotalCount(cache.local_retention_count, { merge: false });
                    } else {
                        setEmailTotalCount(currentEmails.length, { merge: false });
                    }
                    selectedEmailIds.clear();
                    const currentSelectionKey = currentEmailDetail
                        ? getEmailSelectionKey(currentEmailDetail)
                        : '';
                    if (currentEmailId && (
                        deletedItems.some(item => getEmailSelectionKey(item) === currentSelectionKey)
                        || deletedIds.has(String(currentEmailId))
                    )) {
                        currentEmailId = null;
                    }

                    renderEmailList(currentEmails);

                    // If current viewed email was deleted, clear view
                    if (currentEmailDetail && (
                        deletedItems.some(item => getEmailSelectionKey(item) === getEmailSelectionKey(currentEmailDetail))
                        || deletedIds.has(String(currentEmailDetail.id))
                    )) {
                        currentEmailId = null;
                        currentEmailDetail = null;
                        document.getElementById('emailDetail').innerHTML = `
                            <div class="empty-state">
                                <div class="empty-state-icon">🗑️</div>
                                <div class="empty-state-text">邮件已删除</div>
                            </div>
                        `;
                        document.getElementById('emailDetailToolbar').style.display = 'none';
                        resetEmailTranslateUi();
                    }

                    if (failedCount > 0) {
                        console.warn('Deletion errors:', results.flatMap(result => result.errors || []));
                    }
                } else {
                    const firstError = results[0] || {};
                    const errorMessage = firstError.error && firstError.error.message
                        ? firstError.error.message
                        : (firstError.error || '未知错误');
                    showToast('删除失败: ' + errorMessage, 'error');
                }
            } catch (e) {
                showToast('网络错误', 'error');
                console.error(e);
            }
        }

        // 选择邮件
        async function selectEmail(messageId, index, clickedKey) {
            const selectedEmail = findEmailForListAction(clickedKey || messageId, index);
            const selectionKey = selectedEmail ? getEmailSelectionKey(selectedEmail) : String(messageId || '');
            currentEmailId = selectionKey || messageId;
            const requestFolder = currentFolder === 'all'
                ? (selectedEmail?.folder || 'inbox')
                : currentFolder;
            const accountEmail = getEmailAccountAddress(selectedEmail)
                || (!isAggregatedInboxMode() ? currentAccount : '');
            if (!accountEmail) {
                showToast('无法确定邮件所属账号', 'error');
                return;
            }
            // 更新 UI（按 selection key 高亮，避免状态筛选后 DOM 下标错位）
            document.querySelectorAll('.email-item').forEach((item) => {
                const itemKey = item.dataset.emailSelectionKey;
                item.classList.toggle('active', (itemKey || item.dataset.emailId) === currentEmailId);
            });

            // 这里不重置 currentEmailDetail，等到 fetch 成功后再设置

            // 重置信任模式
            const trustCheckbox = document.getElementById('trustEmailCheckbox');
            trustCheckbox.checked = false;
            isTrustedMode = false;
            updateTrustToggleState(trustCheckbox);
            syncRemoteImageToggle();
            resetRemoteImagesAllowance();

            // 显示工具栏
            document.getElementById('emailDetailToolbar').style.display = 'flex';
            const deleteBtn = document.querySelector('#emailDetailToolbar .batch-btn.danger');
            if (deleteBtn) deleteBtn.style.display = '';
            showMobileEmailDetail();

            const clickedRowUnread = Array.from(document.querySelectorAll('.email-item')).some(item => (
                item.classList.contains('unread')
                && (item.dataset.emailSelectionKey || item.dataset.emailId) === currentEmailId
            ));
            const markReadTarget = selectedEmail || {
                id: messageId,
                folder: requestFolder,
                account_email: accountEmail
            };
            if (isEmailUnread(selectedEmail) || clickedRowUnread || !selectedEmail) {
                void requestMarkEmailsAsRead([markReadTarget], { silent: true, keepInUnreadList: true });
            }

            // 加载邮件详情
            const container = document.getElementById('emailDetail');
            container.innerHTML = '<div class="loading"><div class="loading-spinner"></div></div>';

            try {
                const response = await fetchWithTimeout(
                    buildEmailDetailRequestUrl(messageId, requestFolder, selectedEmail || {}),
                    {
                        timeoutMs: EMAIL_DETAIL_REQUEST_TIMEOUT_MS,
                        timeoutMessage: '加载邮件详情超时，请稍后重试'
                    }
                );
                const data = await response.json();

                if (data.success) {
                    currentEmailDetail = {
                        ...data.email,
                        folder: requestFolder,
                        id_mode: data.email?.id_mode || selectedEmail?.id_mode || '',
                        account_id: selectedEmail?.account_id,
                        account_email: accountEmail,
                        note: data.email?.note || selectedEmail?.note || ''
                    };
                    renderEmailDetail(currentEmailDetail);
                } else {
                    handleApiError(data, '加载邮件详情失败');
                    const detailErrorMessage = data.error?.message
                        || (typeof data.error === 'string' ? data.error : '')
                        || '加载失败';
                    const hasProtocolDetails = data.details
                        && typeof data.details === 'object'
                        && Object.keys(data.details).length > 0;
                    if (hasProtocolDetails) {
                        window._lastFetchErrorDetails = data.details;
                    }
                    container.innerHTML = `
                        <div class="empty-state">
                            <div class="empty-state-icon">⚠️</div>
                            <div class="empty-state-text"></div>
                            ${hasProtocolDetails ? '<div class="empty-state-actions" style="margin-top:12px;"><a href="javascript:void(0)" class="email-detail-error-link" style="color:#409eff;text-decoration:underline;">点击查看详情</a></div>' : ''}
                        </div>
                    `;
                    const errorText = container.querySelector('.empty-state-text');
                    if (errorText) {
                        errorText.textContent = detailErrorMessage;
                    }
                    const detailLink = container.querySelector('.email-detail-error-link');
                    if (detailLink) {
                        detailLink.addEventListener('click', () => {
                            showEmailFetchErrorModal(window._lastFetchErrorDetails);
                        });
                    }
                }
            } catch (error) {
                const errorMessage = isTimeoutAbortError(error)
                    ? '加载邮件详情超时，请重试'
                    : '网络错误，请重试';
                container.innerHTML = `
                    <div class="empty-state">
                        <div class="empty-state-icon">⚠️</div>
                        <div class="empty-state-text">${errorMessage}</div>
                    </div>
                `;
            }
        }

        const BLOCK_REMOTE_IMAGES_STORAGE_KEY = 'outlook_block_remote_images';
        let remoteImagesMessageKey = null;
        let remoteImagesEmail = null;
        let remoteImagesAllowed = false;
        let remoteImageBlockingOverride = null;
        let remoteImageStorageListening = false;

        function remoteImageMessageKey(email) {
            return [
                getEmailAccountAddress(email) || (!isAggregatedInboxMode() ? currentAccount : '') || '',
                email?.folder || currentFolder || '',
                email?.id || ''
            ].join('\n');
        }

        function isRemoteImageBlockingEnabled() {
            if (remoteImageBlockingOverride !== null) return remoteImageBlockingOverride;
            try {
                return localStorage.getItem(BLOCK_REMOTE_IMAGES_STORAGE_KEY) === 'true';
            } catch (error) {
                return false;
            }
        }

        function resetRemoteImagesAllowance() {
            remoteImagesMessageKey = null;
            remoteImagesEmail = null;
            remoteImagesAllowed = false;
            if (document.getElementById('fullscreenEmailModal')?.classList.contains('show')) {
                closeFullscreenEmail();
            }
            document.getElementById('fullscreenEmailContent')?.replaceChildren();
        }

        function rerenderRemoteImagesEmail() {
            if (document.getElementById('fullscreenEmailModal')?.classList.contains('show')) closeFullscreenEmail();
            document.getElementById('fullscreenEmailContent')?.replaceChildren();
            if (!remoteImagesEmail || !document.getElementById('emailBodyFrame')) return;
            renderEmailDetail(remoteImagesEmail);
        }

        function syncRemoteImageToggle() {
            if (!remoteImageStorageListening) {
                remoteImageStorageListening = true;
                window.addEventListener('storage', (event) => {
                    if (event.key !== BLOCK_REMOTE_IMAGES_STORAGE_KEY && event.key !== null) return;
                    remoteImageBlockingOverride = null;
                    syncRemoteImageToggle();
                    if (!isRemoteImageBlockingEnabled()) return;
                    remoteImagesAllowed = false;
                    rerenderRemoteImagesEmail();
                });
            }
            const checkbox = document.getElementById('blockRemoteImagesCheckbox');
            if (!checkbox) return;
            checkbox.checked = isRemoteImageBlockingEnabled();
            updateTrustToggleState(checkbox);
        }

        function toggleRemoteImageBlocking(checkbox) {
            try {
                localStorage.setItem(BLOCK_REMOTE_IMAGES_STORAGE_KEY, String(checkbox.checked));
                remoteImageBlockingOverride = null;
            } catch (error) {
                remoteImageBlockingOverride = checkbox.checked;
                showToast('设置未能保存，只在当前页面生效', 'warning');
            }
            updateTrustToggleState(checkbox);
            remoteImagesAllowed = false;
            rerenderRemoteImagesEmail();
        }

        function emailBodyPurifyConfig() {
            if (isTrustedMode || typeof DOMPurify === 'undefined' || !DOMPurify.sanitize) return null;
            return {
                FORCE_BODY: true,
                ALLOWED_TAGS: ['a', 'b', 'i', 'u', 'strong', 'em', 'p', 'br', 'div', 'span', 'img', 'picture', 'source', 'style', 'table', 'tr', 'td', 'th', 'thead', 'tbody', 'ul', 'ol', 'li', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'blockquote', 'pre', 'code'],
                ALLOWED_ATTR: ['href', 'src', 'srcset', 'sizes', 'media', 'type', 'background', 'alt', 'title', 'style', 'class', 'width', 'height', 'align', 'border', 'cellpadding', 'cellspacing'],
                ALLOW_DATA_ATTR: false,
                FORBID_TAGS: ['script', 'iframe', 'object', 'embed', 'form', 'input', 'button'],
                FORBID_ATTR: ['onerror', 'onload', 'onclick', 'onmouseover', 'onfocus', 'onblur']
            };
        }

        function showRemoteImagesNotice(iframe, blockedCount) {
            if (!iframe || !blockedCount) return;
            const notice = document.createElement('div');
            notice.className = 'remote-images-notice';
            notice.innerHTML = `<span>已拦截 ${blockedCount} 处远程图片或样式</span><button type="button">加载此封图片</button>`;
            notice.querySelector('button').addEventListener('click', () => {
                remoteImagesAllowed = true;
                renderEmailDetail(remoteImagesEmail);
            });
            iframe.before(notice);
        }

        // 渲染邮件详情
        function renderEmailDetail(email) {
            cleanupNormalDetailIframeResizeResources();
            const messageKey = remoteImageMessageKey(email);
            if (remoteImagesMessageKey !== messageKey) {
                remoteImagesMessageKey = messageKey;
                remoteImagesAllowed = false;
                if (document.getElementById('fullscreenEmailModal')?.classList.contains('show')) closeFullscreenEmail();
                document.getElementById('fullscreenEmailContent')?.replaceChildren();
            }
            remoteImagesEmail = email;
            syncRemoteImageToggle();
            const container = document.getElementById('emailDetail');
            const compactMobileMeta = typeof isMobileLayout === 'function' && isMobileLayout();

            const isHtml = email.body_type === 'html' ||
                (email.body && (email.body.includes('<html') || email.body.includes('<div') || email.body.includes('<p>')));

            const bodyContent = isHtml
                ? `<iframe id="emailBodyFrame" sandbox="allow-same-origin allow-popups allow-popups-to-escape-sandbox" onload="adjustIframeHeight(this)"></iframe>`
                : `<div class="email-body-text">${escapeHtml(email.body)}</div>`;

            const detailMetaRows = `
                <div class="email-detail-meta-row">
                    <span class="email-detail-meta-label">发件人</span>
                    <span class="email-detail-meta-value">${escapeHtml(email.from)}</span>
                </div>
                <div class="email-detail-meta-row">
                    <span class="email-detail-meta-label">收件人</span>
                    <span class="email-detail-meta-value email-detail-meta-value--with-action">
                        <span class="email-detail-meta-text">${escapeHtml(email.to || '-')}</span>
                        <button type="button" class="btn btn-sm btn-secondary email-detail-history-btn" onclick="showEmailContactHistoryModal()">往来邮件</button>
                    </span>
                </div>
                ${email.cc ? `
                <div class="email-detail-meta-row">
                    <span class="email-detail-meta-label">抄送</span>
                    <span class="email-detail-meta-value">${escapeHtml(email.cc)}</span>
                </div>
                ` : ''}
                <div class="email-detail-meta-row">
                    <span class="email-detail-meta-label">时间</span>
                    <span class="email-detail-meta-value">${formatDate(email.date)}</span>
                </div>
                ${renderEmailDetailNoteRow(email)}
            `;

            const orderSummary = renderShopifyOrderSummary(email);
            const detailHeader = compactMobileMeta
                ? `
                <div class="email-detail-header email-detail-header--compact">
                    <div class="email-detail-subject">${escapeHtml(email.subject || '无主题')}${isShopifyOrderEmail(email) ? renderShopifyOrderBadge() : ''}${isSelfCopyEmail(email) ? renderSelfCopyBadge() : ''}</div>
                    <div class="email-detail-meta-inline">
                        <span class="email-detail-meta-inline__from">${escapeHtml(email.from || '未知发件人')}</span>
                        <span class="email-detail-meta-inline__dot"></span>
                        <span class="email-detail-meta-inline__time">${formatDate(email.date)}</span>
                    </div>
                    <details class="email-detail-meta-collapsible">
                        <summary class="email-detail-meta-collapsible__summary">查看邮件信息</summary>
                        <div class="email-detail-meta email-detail-meta--compact">
                            ${detailMetaRows}
                        </div>
                    </details>
                    ${orderSummary}
                </div>
                `
                : `
                <div class="email-detail-header${orderSummary ? ' email-detail-header--order' : ''}">
                    <div class="email-detail-subject">${escapeHtml(email.subject || '无主题')}${isShopifyOrderEmail(email) ? renderShopifyOrderBadge() : ''}${isSelfCopyEmail(email) ? renderSelfCopyBadge() : ''}</div>
                    <div class="email-detail-meta">
                        ${detailMetaRows}
                    </div>
                    ${orderSummary}
                </div>
                `;

            container.innerHTML = `
                ${detailHeader}
                <div class="email-detail-body">
                    ${renderAttachmentSection(email)}
                    ${bodyContent}
                </div>
            `;

            emailTranslateViewMode = 'original';
            emailTranslateActiveProvider = '';
            emailTranslateInFlightProvider = '';
            updateTranslateEmailButtonLabel();

            // 如果是 HTML 内容，设置 iframe 内容
            if (isHtml) {
                const iframe = document.getElementById('emailBodyFrame');
                if (iframe) {
                    const inlineImageOptions = getEmailPrivacyInlineImageOptions(email);
                    const purifyConfig = emailBodyPurifyConfig();
                    const blockRemote = isRemoteImageBlockingEnabled() && !remoteImagesAllowed && window.RemoteContentPolicy;
                    let bodyHtml = email.body || '';
                    let blockedRemoteCount = 0;
                    if (blockRemote) {
                        const blocked = RemoteContentPolicy.blockRemoteContent(bodyHtml, purifyConfig);
                        bodyHtml = blocked.html;
                        blockedRemoteCount = blocked.blocked;
                    }
                    bodyHtml = rewriteEmailHtmlInlineImages(bodyHtml, email, inlineImageOptions);
                    const sanitize = blockRemote || !purifyConfig
                        ? undefined
                        : html => DOMPurify.sanitize(html, purifyConfig);

                    MailPrivacy.mount(iframe, bodyHtml, {
                        sanitize,
                        allowExternal: !blockRemote,
                        suppressNotice: !!blockRemote,
                        keepRelativeImages: !!blockRemote,
                        ...inlineImageOptions,
                        style: `
                                body {
                                    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
                                    font-size: 15px;
                                    line-height: 1.6;
                                    color: #333;
                                    margin: 0;
                                    padding: 0;
                                    background-color: #ffffff;
                                }
                                img {
                                    max-width: 100%;
                                    height: auto;
                                }
                                a {
                                    color: #0078d4;
                                }
                        `
                    });
                    showRemoteImagesNotice(iframe, blockedRemoteCount);
                }
            }
        }

        // 动态调整 iframe 高度
        function adjustIframeHeight(iframe) {
            cleanupNormalDetailIframeResizeResources();
            try {
                const adjustHeight = () => {
                    if (!iframe.isConnected) {
                        return;
                    }
                    if (iframe.contentDocument && iframe.contentDocument.body) {
                        const body = iframe.contentDocument.body;
                        const html = iframe.contentDocument.documentElement;
                        const height = Math.max(
                            body.scrollHeight,
                            body.offsetHeight,
                            html.clientHeight,
                            html.scrollHeight,
                            html.offsetHeight
                        );
                        iframe.style.height = Math.max(height + 100, 600) + 'px';
                    }
                };

                adjustHeight();
                [100, 300, 500, 1000, 2000].forEach(delay => {
                    normalDetailIframeResizeResources.timers.push(window.setTimeout(adjustHeight, delay));
                });

                if (iframe.contentDocument) {
                    normalDetailIframeResizeResources.observer = new MutationObserver(adjustHeight);
                    normalDetailIframeResizeResources.observer.observe(iframe.contentDocument.body, {
                        childList: true,
                        subtree: true,
                        attributes: true
                    });

                    const images = iframe.contentDocument.querySelectorAll('img');
                    images.forEach(img => {
                        img.addEventListener('load', adjustHeight);
                        img.addEventListener('error', adjustHeight);
                    });
                }
            } catch (e) {
                console.log('Cannot adjust iframe height:', e);
            }
        }

        // 全屏查看邮件
        let currentFullscreenEmail = null;
        let currentRawEmailSource = '';
        let currentRawEmailFilename = 'message.eml';

        function openFullscreenEmail() {
            const emailDetail = document.getElementById('emailDetail');
            const modal = document.getElementById('fullscreenEmailModal');
            const content = document.getElementById('fullscreenEmailContent');
            const title = document.getElementById('fullscreenEmailTitle');

            // 获取当前邮件的标题
            const subjectElement = emailDetail.querySelector('.email-detail-subject');
            if (subjectElement) {
                title.textContent = subjectElement.textContent;
            }

            // 克隆邮件内容
            const emailHeader = emailDetail.querySelector('.email-detail-header');
            const emailBody = emailDetail.querySelector('.email-detail-body');

            if (emailHeader && emailBody) {
                cleanupFullscreenIframeResizeResources();
                // 清空内容
                content.innerHTML = '';

                // 克隆头部信息
                const headerClone = emailHeader.cloneNode(true);
                content.appendChild(headerClone);

                // 处理邮件正文
                const iframe = emailBody.querySelector('iframe');
                const textContent = emailBody.querySelector('.email-body-text');

                if (iframe) {
                    // 如果是 HTML 邮件，创建新的 iframe
                    const newIframe = document.createElement('iframe');
                    newIframe.id = 'fullscreenEmailBodyFrame';
                    newIframe.style.width = '100%';
                    newIframe.style.border = 'none';
                    newIframe.style.backgroundColor = '#ffffff';
                    newIframe.setAttribute('sandbox', 'allow-same-origin allow-popups allow-popups-to-escape-sandbox');

                    const notice = emailBody.querySelector('.remote-images-notice');
                    if (notice) {
                        const noticeClone = notice.cloneNode(true);
                        const loadButton = noticeClone.querySelector('button');
                        if (loadButton) {
                            loadButton.addEventListener('click', () => {
                                remoteImagesAllowed = true;
                                renderEmailDetail(remoteImagesEmail);
                                const fresh = document.getElementById('emailBodyFrame');
                                if (fresh) MailPrivacy.cloneView(fresh, newIframe);
                                noticeClone.remove();
                            });
                        }
                        content.appendChild(noticeClone);
                    }
                    content.appendChild(newIframe);
                    MailPrivacy.cloneView(iframe, newIframe);

                    // 调整 iframe 高度
                    newIframe.onload = function () {
                        adjustFullscreenIframeHeight(newIframe);
                    };
                } else if (textContent) {
                    // 如果是纯文本邮件，直接克隆
                    const textClone = textContent.cloneNode(true);
                    content.appendChild(textClone);
                }

                // 显示模态框
                modal.classList.add('show');
                updateModalBodyState();
            }
        }

        // 切换信任模式
        function updateTrustToggleState(checkbox) {
            checkbox?.closest('.email-trust-toggle')?.classList.toggle('is-active', !!checkbox?.checked);
        }

        async function toggleTrustMode(checkbox) {
            updateTrustToggleState(checkbox);
            if (checkbox.checked) {
                if (await showConfirmModal('⚠️ 警告：启用信任模式将直接显示邮件原始内容，不进行任何安全过滤。\n\n这可能包含恶意脚本或不安全的内容。您确定要继续吗？', { title: '启用信任模式', confirmText: '确认启用' })) {
                    isTrustedMode = true;
                    if (currentEmailDetail) {
                        renderEmailDetail(currentEmailDetail);
                    }
                } else {
                    checkbox.checked = false;
                    updateTrustToggleState(checkbox);
                }
            } else {
                isTrustedMode = false;
                if (currentEmailDetail) {
                    renderEmailDetail(currentEmailDetail);
                }
            }
        }

        function closeFullscreenEmail() {
            cleanupFullscreenIframeResizeResources();
            const modal = document.getElementById('fullscreenEmailModal');
            if (!modal) return;
            modal.classList.remove('show');
            updateModalBodyState();
        }

        const emailTranslateCache = {};
        let emailTranslateViewMode = 'original';
        let emailTranslateActiveProvider = '';
        let emailTranslateInFlightProvider = '';

        function getEmailTranslateCacheKey(email = currentEmailDetail) {
            if (!email) return '';
            const account = String(email.account_email || currentAccount || '').trim();
            const messageId = String(email.id || '').trim();
            if (!account || !messageId) return '';
            return `${account}|${messageId}`;
        }

        function getEmailTranslateBucket(cacheKey) {
            if (!cacheKey) return null;
            if (!emailTranslateCache[cacheKey]) {
                emailTranslateCache[cacheKey] = {};
            }
            return emailTranslateCache[cacheKey];
        }

        function providerDisplayName(provider, model) {
            if (provider === 'mymemory') return 'MyMemory 免费翻译';
            if (['ai', 'gemini', 'deepseek', 'openai'].includes(provider)) {
                const name = provider === 'openai' ? 'OpenAI' : String(provider).toUpperCase();
                return model ? `AI 翻译（${name} / ${model}）` : 'AI 翻译';
            }
            return provider ? `翻译（${provider}）` : '翻译';
        }

        function updateTranslateEmailButtonLabel() {
            const configs = [
                {
                    provider: 'mymemory',
                    btnId: 'translateEmailBtn',
                    textId: 'translateEmailBtnText',
                    idle: '免费翻译',
                    busy: '翻译中…',
                },
                {
                    provider: 'ai',
                    btnId: 'aiTranslateEmailBtn',
                    textId: 'aiTranslateEmailBtnText',
                    idle: 'AI翻译',
                    busy: 'AI翻译中…',
                },
            ];
            const cacheKey = getEmailTranslateCacheKey();
            const bucket = cacheKey ? emailTranslateCache[cacheKey] : null;

            configs.forEach((cfg) => {
                const textEl = document.getElementById(cfg.textId);
                const btn = document.getElementById(cfg.btnId);
                if (!textEl || !btn) return;
                if (emailTranslateInFlightProvider) {
                    btn.disabled = true;
                    textEl.textContent = emailTranslateInFlightProvider === cfg.provider ? cfg.busy : cfg.idle;
                    return;
                }
                btn.disabled = false;
                const hasCache = !!(bucket && bucket[cfg.provider]);
                if (!hasCache) {
                    textEl.textContent = cfg.idle;
                    return;
                }
                if (
                    emailTranslateViewMode === 'translation'
                    && emailTranslateActiveProvider === cfg.provider
                ) {
                    textEl.textContent = '显示原文';
                    return;
                }
                textEl.textContent = '显示译文';
            });
        }

        function setEmailOriginalBodyVisible(visible) {
            const detailBody = document.querySelector('#emailDetail .email-detail-body');
            if (!detailBody) return;
            detailBody.querySelectorAll('#emailBodyFrame, .email-body-text').forEach((node) => {
                node.style.display = visible ? '' : 'none';
            });
            detailBody.querySelectorAll('.mail-privacy-notice').forEach((node) => {
                node.style.display = visible ? '' : 'none';
            });
        }

        function ensureEmailTranslatePanel() {
            const detailBody = document.querySelector('#emailDetail .email-detail-body');
            if (!detailBody) return null;
            let panel = detailBody.querySelector('.email-translate-panel');
            if (panel) return panel;
            panel = document.createElement('div');
            panel.className = 'email-translate-panel';
            panel.innerHTML = `
                <div class="email-translate-panel__head">
                    <div class="email-translate-panel__title">中文译文</div>
                    <button type="button" class="email-translate-panel__toggle" id="emailTranslateToggleBtn">显示原文</button>
                </div>
                <div class="email-translate-panel__subject" id="emailTranslateSubject"></div>
                <div class="email-translate-panel__body" id="emailTranslateBody"></div>
                <div class="email-translate-panel__foot"></div>
            `;
            const firstChild = detailBody.firstElementChild;
            if (firstChild) {
                detailBody.insertBefore(panel, firstChild);
            } else {
                detailBody.appendChild(panel);
            }
            const toggleBtn = panel.querySelector('#emailTranslateToggleBtn');
            if (toggleBtn) {
                toggleBtn.addEventListener('click', () => {
                    emailTranslateViewMode = emailTranslateViewMode === 'translation' ? 'original' : 'translation';
                    applyEmailTranslateViewMode();
                });
            }
            return panel;
        }

        function applyEmailTranslateViewMode() {
            const panel = document.querySelector('#emailDetail .email-translate-panel');
            const showingTranslation = emailTranslateViewMode === 'translation';
            if (panel) {
                panel.style.display = showingTranslation ? '' : 'none';
                const toggleBtn = panel.querySelector('#emailTranslateToggleBtn');
                if (toggleBtn) {
                    toggleBtn.textContent = showingTranslation ? '显示原文' : '显示译文';
                }
            }
            setEmailOriginalBodyVisible(!showingTranslation);
            updateTranslateEmailButtonLabel();
        }

        function renderEmailTranslatePanel(payload, providerKey) {
            const panel = ensureEmailTranslatePanel();
            if (!panel) return;
            const subjectEl = document.getElementById('emailTranslateSubject');
            const bodyEl = document.getElementById('emailTranslateBody');
            const subjectZh = String(payload?.subject_translation || '').trim();
            const bodyZh = String(payload?.body_translation || payload?.translation || '').trim();
            if (subjectEl) {
                if (subjectZh) {
                    subjectEl.style.display = '';
                    subjectEl.textContent = subjectZh;
                } else {
                    subjectEl.style.display = 'none';
                    subjectEl.textContent = '';
                }
            }
            if (bodyEl) {
                bodyEl.textContent = bodyZh || '（译文为空）';
            }
            const foot = panel.querySelector('.email-translate-panel__foot');
            if (foot) {
                const notes = [providerDisplayName(payload?.provider || providerKey, payload?.model)];
                if (payload?.truncated) notes.push('原文过长已截断');
                foot.textContent = notes.join(' · ');
            }
            emailTranslateActiveProvider = providerKey;
            emailTranslateViewMode = 'translation';
            applyEmailTranslateViewMode();
        }

        function resetEmailTranslateUi() {
            emailTranslateViewMode = 'original';
            emailTranslateActiveProvider = '';
            emailTranslateInFlightProvider = '';
            const panel = document.querySelector('#emailDetail .email-translate-panel');
            if (panel) panel.remove();
            setEmailOriginalBodyVisible(true);
            updateTranslateEmailButtonLabel();
        }

        function stripEmbeddedMediaForTranslate(value) {
            return String(value || '')
                .replace(/data:image\/[a-z0-9.+-]+;base64,[a-z0-9+/=\s]+/gi, '[图片]')
                .replace(/<img\b[^>]*>/gi, '[图片]')
                .replace(/[A-Za-z0-9+/]{400,}={0,2}/g, '[附件内容已省略]');
        }

        function buildEmailTranslateRequestPayload(email = currentEmailDetail) {
            const body = stripEmbeddedMediaForTranslate(email?.body || '');
            const isHtml = email?.body_type === 'html'
                || (body && (body.includes('<html') || body.includes('<div') || body.includes('<p>')));
            const attachments = Array.isArray(email?.attachments)
                ? email.attachments
                    .map(item => String(item?.name || item?.filename || '').trim())
                    .filter(Boolean)
                : [];
            return {
                subject: String(email?.subject || '').trim(),
                html: isHtml ? body : '',
                text: isHtml ? '' : body,
                attachments,
                source_lang: 'en',
            };
        }

        async function ensureAiTranslateReady() {
            try {
                const response = await fetchWithTimeout('/api/ai/status');
                const data = await response.json().catch(() => ({}));
                if (!data.enabled) {
                    showToast('请先在 /ai 启用 AI', 'error');
                    return false;
                }
                if (!data.ready) {
                    showToast('请先在 /ai 配置当前提供商 API Key', 'error');
                    return false;
                }
                return true;
            } catch (error) {
                showToast(error?.message || '无法读取 AI 状态', 'error');
                return false;
            }
        }

        async function toggleEmailTranslation(provider = 'mymemory') {
            const providerKey = provider === 'ai' ? 'ai' : 'mymemory';
            if (!currentEmailDetail) {
                showToast('请先选择一封邮件', 'warning');
                return;
            }
            if (emailTranslateInFlightProvider) return;

            const cacheKey = getEmailTranslateCacheKey(currentEmailDetail);
            if (!cacheKey) {
                showToast('无法识别当前邮件', 'error');
                return;
            }

            const bucket = getEmailTranslateBucket(cacheKey);
            const cached = bucket[providerKey];
            if (cached) {
                if (
                    emailTranslateViewMode === 'translation'
                    && emailTranslateActiveProvider === providerKey
                ) {
                    emailTranslateViewMode = 'original';
                    applyEmailTranslateViewMode();
                } else {
                    renderEmailTranslatePanel(cached, providerKey);
                }
                return;
            }

            if (providerKey === 'ai') {
                const ready = await ensureAiTranslateReady();
                if (!ready) return;
            }

            const payload = buildEmailTranslateRequestPayload();
            if (!payload.subject && !payload.html && !payload.text) {
                showToast('当前邮件没有可翻译内容', 'warning');
                return;
            }

            emailTranslateInFlightProvider = providerKey;
            updateTranslateEmailButtonLabel();
            const endpoint = providerKey === 'ai' ? '/api/ai/translate' : '/api/emails/translate';
            try {
                const response = await fetchWithTimeout(endpoint, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(payload),
                    timeoutMs: providerKey === 'ai' ? 90000 : 60000,
                    timeoutMessage: '翻译超时，请稍后重试',
                });
                const data = await response.json().catch(() => ({}));
                if (!response.ok || !data.success) {
                    handleApiError(data, data.error || '翻译失败');
                    return;
                }
                bucket[providerKey] = {
                    translation: data.translation || '',
                    subject_translation: data.subject_translation || '',
                    body_translation: data.body_translation || '',
                    provider: data.provider || providerKey,
                    model: data.model || '',
                    truncated: !!data.truncated,
                };
                renderEmailTranslatePanel(bucket[providerKey], providerKey);
                showToast(data.truncated ? '已翻译（原文过长已截断）' : '翻译完成', 'success');
            } catch (error) {
                showToast(error?.message || '翻译失败', 'error');
            } finally {
                emailTranslateInFlightProvider = '';
                updateTranslateEmailButtonLabel();
            }
        }

        async function openRawEmailModal() {
            if (!currentEmailDetail || !currentEmailDetail.id || !currentAccount) {
                showToast('请先选择一封邮件', 'warning');
                return;
            }

            const modal = document.getElementById('rawEmailModal');
            const content = document.getElementById('rawEmailContent');
            const title = document.getElementById('rawEmailTitle');
            const warning = document.getElementById('rawEmailWarning');
            if (!modal || !content) return;

            currentRawEmailSource = '';
            currentRawEmailFilename = `${currentEmailDetail.id || 'message'}.eml`;
            title.textContent = currentEmailDetail.subject ? `原始邮件：${currentEmailDetail.subject}` : '原始邮件';
            warning.textContent = '原始邮件包含完整邮件头和路由信息，请谨慎分享。';
            content.textContent = '正在加载原始邮件源码...';
            modal.classList.add('show');
            updateModalBodyState();

            const folder = encodeURIComponent(currentEmailDetail.folder || currentFolder || 'inbox');
            const method = encodeURIComponent(getCurrentEmailRemoteActionMethod(currentEmailDetail));
            try {
                const response = await fetchWithTimeout(
                    `/api/email/${encodeURIComponent(currentAccount)}/${encodeURIComponent(currentEmailDetail.id)}/raw?method=${method}&folder=${folder}`,
                    {
                        timeoutMs: EMAIL_DETAIL_REQUEST_TIMEOUT_MS,
                        timeoutMessage: '加载原始邮件超时，请稍后重试'
                    }
                );
                const data = await response.json();
                if (!data.success) {
                    handleApiError(data, '加载原始邮件失败');
                    content.textContent = data.error && data.error.message ? data.error.message : (data.error || '加载原始邮件失败');
                    return;
                }
                currentRawEmailSource = data.raw || '';
                currentRawEmailFilename = data.filename || currentRawEmailFilename;
                if (data.warning) {
                    warning.textContent = data.warning;
                }
                content.textContent = currentRawEmailSource || '原始邮件为空';
            } catch (error) {
                const errorMessage = isTimeoutAbortError(error)
                    ? '加载原始邮件超时，请重试'
                    : '网络错误，请重试';
                content.textContent = errorMessage;
                showToast(errorMessage, 'error');
            }
        }

        function closeRawEmailModal() {
            const modal = document.getElementById('rawEmailModal');
            if (!modal) return;
            modal.classList.remove('show');
            updateModalBodyState();
        }

        function closeRawEmailOnBackdrop(event) {
            if (event.target.id === 'rawEmailModal') {
                closeRawEmailModal();
            }
        }

        async function copyRawEmailSource() {
            if (!currentRawEmailSource) {
                showToast('暂无可复制的原始邮件内容', 'warning');
                return;
            }
            try {
                await navigator.clipboard.writeText(currentRawEmailSource);
                showToast('原始邮件已复制');
            } catch (error) {
                showToast('复制失败，请手动选择复制', 'error');
            }
        }

        function downloadRawEmailSource() {
            if (!currentRawEmailSource) {
                showToast('暂无可下载的原始邮件内容', 'warning');
                return;
            }
            const blob = new Blob([currentRawEmailSource], { type: 'message/rfc822;charset=utf-8' });
            triggerAttachmentDownload(blob, currentRawEmailFilename || 'message.eml');
            showToast('原始邮件下载已开始');
        }

        function closeFullscreenEmailOnBackdrop(event) {
            // 只有点击背景时才关闭，点击内容区域不关闭
            if (event.target.id === 'fullscreenEmailModal') {
                closeFullscreenEmail();
            }
        }

        function adjustFullscreenIframeHeight(iframe) {
            cleanupFullscreenIframeResizeResources();
            try {
                const adjustHeight = () => {
                    if (!iframe.isConnected) {
                        return;
                    }
                    if (iframe.contentDocument && iframe.contentDocument.body) {
                        const body = iframe.contentDocument.body;
                        const html = iframe.contentDocument.documentElement;
                        const height = Math.max(
                            body.scrollHeight,
                            body.offsetHeight,
                            html.clientHeight,
                            html.scrollHeight,
                            html.offsetHeight
                        );
                        iframe.style.height = (height + 100) + 'px';
                    }
                };

                adjustHeight();
                [100, 300, 500, 1000].forEach(delay => {
                    fullscreenIframeResizeResources.timers.push(window.setTimeout(adjustHeight, delay));
                });

                if (iframe.contentDocument) {
                    fullscreenIframeResizeResources.observer = new MutationObserver(adjustHeight);
                    fullscreenIframeResizeResources.observer.observe(iframe.contentDocument.body, {
                        childList: true,
                        subtree: true,
                        attributes: true
                    });

                    const images = iframe.contentDocument.querySelectorAll('img');
                    images.forEach(img => {
                        img.addEventListener('load', adjustHeight);
                        img.addEventListener('error', adjustHeight);
                    });
                }
            } catch (e) {
                console.log('Cannot adjust fullscreen iframe height:', e);
            }
        }
        // 显示邮件列表（移动端）
        function showEmailList({ scheduleLoadCheck = true } = {}) {
            document.getElementById('emailListPanel').classList.remove('hidden');
            isListVisible = true;
            document.getElementById('toggleListText').textContent = '隐藏列表';
            closeMobilePanels();
            closeNavbarActionsMenu();
            updateMobileContext();
            if (scheduleLoadCheck) {
                scheduleEmailListLoadCheck(0);
            }
        }

        function syncEmailSearchClearButton() {
            const clearBtn = document.getElementById('emailSearchClearBtn');
            if (clearBtn) {
                clearBtn.hidden = !getEmailSearchKeyword();
            }
        }

        function setEmailKeyword(keyword, options = {}) {
            const previousKeyword = getEmailSearchKeyword();
            currentEmailKeyword = String(keyword || '').trim();
            if (getEmailSearchKeyword() !== previousKeyword) {
                openedUnreadEmailKeys.clear();
            }
            const input = document.getElementById('emailKeywordInput');
            if (input && input.value !== currentEmailKeyword) {
                input.value = currentEmailKeyword;
            }
            syncEmailSearchClearButton();
            if (!currentEmailKeyword) {
                keywordSearchSeq += 1;
                clearKeywordSearchResults();
            }
            if (options.search === false) {
                return;
            }
            if (!currentEmailKeyword) {
                setMailSyncStatus('');
            }
            if (typeof renderEmailList === 'function') {
                renderEmailList(currentEmails);
            } else {
                updateEmailCountDisplay();
            }
            if (currentEmailKeyword) {
                void hydrateEmailSearchFromLocal();
            }
        }

        function isCurrentKeywordSearchContext(context) {
            if (!context || context.seq !== keywordSearchSeq) {
                return false;
            }
            if (context.keyword !== getEmailSearchKeyword()) {
                return false;
            }
            if (context.folder !== currentFolder) {
                return false;
            }
            if (context.status !== String(currentEmailStatusFilter || 'all').trim().toLowerCase()) {
                return false;
            }
            if (context.aggregated !== isAggregatedInboxMode()) {
                return false;
            }
            return context.aggregated || context.account === currentAccount;
        }

        async function hydrateEmailSearchFromLocal(options = {}) {
            const append = options.append === true;
            const keyword = getEmailSearchKeyword();
            if (!keyword || isTempEmailGroup || currentMethod === 'cloudflare-admin') {
                return false;
            }
            if (typeof isNormalMailLocalRetentionEnabled !== 'function' || !isNormalMailLocalRetentionEnabled()) {
                setMailSyncStatus('本地存储未启用，只能筛选已加载的邮件');
                return false;
            }
            if (!isAggregatedInboxMode() && !currentAccount) {
                return false;
            }
            if (append && !Array.isArray(keywordSearchEmails)) {
                return false;
            }

            if (!append) {
                keywordSearchSeq += 1;
                clearKeywordSearchResults();
                keywordSearchLoading = true;
                setMailSyncStatus('正在搜索邮箱…');
                if (typeof renderEmailList === 'function') {
                    renderEmailList(currentEmails);
                }
            }

            const aggregated = isAggregatedInboxMode();
            const status = String(currentEmailStatusFilter || 'all').trim().toLowerCase();
            const skip = append ? keywordSearchNextSkip : 0;
            const top = EMAIL_KEYWORD_SEARCH_PAGE_SIZE;
            const context = {
                seq: keywordSearchSeq,
                keyword,
                account: currentAccount,
                folder: currentFolder,
                status,
                aggregated
            };
            const requestParams = {
                source: 'local',
                folder: context.folder,
                skip,
                top,
                keyword
            };
            if (status && status !== 'all') {
                requestParams.status = status;
            }

            try {
                const url = aggregated
                    ? buildAggregatedEmailsUrl(requestParams)
                    : buildEmailListRequestUrl(context.account, requestParams);
                const response = await fetchWithTimeout(url, {
                    timeoutMs: EMAIL_LIST_REQUEST_TIMEOUT_MS,
                    timeoutMessage: '搜索邮件超时'
                });
                const data = await response.json();
                if (!isCurrentKeywordSearchContext(context)) {
                    return false;
                }
                if (!data || data.success !== true) {
                    keywordSearchLoading = false;
                    setMailSyncStatus('搜索邮件失败');
                    return false;
                }

                const page = normalizeEmailListItems(data.emails);
                keywordSearchEmails = append
                    ? (keywordSearchEmails || []).concat(page)
                    : page;
                keywordSearchHasMore = data.has_more === true;
                keywordSearchNextSkip = aggregated ? skip + top : skip + page.length;
                if (Object.prototype.hasOwnProperty.call(data, 'count')) {
                    keywordSearchTotal = Number(data.count) || keywordSearchEmails.length;
                } else {
                    keywordSearchTotal = Math.max(keywordSearchTotal || 0, keywordSearchEmails.length);
                }
                keywordSearchLoading = false;
                const found = keywordSearchTotal || keywordSearchEmails.length;
                setMailSyncStatus(found ? `已在本地邮件中找到 ${found} 封` : '没有找到匹配的邮件');
                renderEmailList(keywordSearchEmails);
                if (typeof scheduleEmailListLoadCheck === 'function') {
                    scheduleEmailListLoadCheck(80);
                }
                return page.length > 0;
            } catch (error) {
                if (!isCurrentKeywordSearchContext(context)) {
                    return false;
                }
                keywordSearchLoading = false;
                setMailSyncStatus(isTimeoutAbortError(error) ? '搜索邮件超时' : '搜索邮件失败');
                if (!append && typeof renderEmailList === 'function') {
                    renderEmailList(currentEmails);
                }
                return false;
            }
        }

        async function loadMoreMailboxKeywordSearch() {
            if (!keywordSearchHasMoreResults()) {
                return false;
            }
            return hydrateEmailSearchFromLocal({ append: true });
        }

        function initEmailKeywordSearch() {
            const input = document.getElementById('emailKeywordInput');
            if (!input || input.dataset.bound === 'true') {
                return;
            }
            input.dataset.bound = 'true';
            const applySearch = typeof debounce === 'function'
                ? debounce(() => setEmailKeyword(input.value), 280)
                : () => setEmailKeyword(input.value);
            input.addEventListener('input', applySearch);
            input.addEventListener('keydown', event => {
                if (event.key === 'Enter') {
                    event.preventDefault();
                    setEmailKeyword(input.value);
                }
                if (event.key === 'Escape') {
                    event.preventDefault();
                    setEmailKeyword('');
                }
            });
            const clearBtn = document.getElementById('emailSearchClearBtn');
            if (clearBtn) {
                clearBtn.addEventListener('click', () => setEmailKeyword(''));
            }
            syncEmailSearchClearButton();
        }

        function clampEmailFetchTop(value) {
            const parsed = Number.parseInt(String(value ?? '').trim(), 10);
            if (!Number.isFinite(parsed)) {
                return EMAIL_FETCH_TOP_DEFAULT;
            }
            return Math.min(EMAIL_FETCH_TOP_MAX, Math.max(EMAIL_FETCH_TOP_MIN, parsed));
        }

        function getEmailFetchTop() {
            const input = document.getElementById('emailFetchTopInput');
            if (input) {
                return clampEmailFetchTop(input.value);
            }
            try {
                return clampEmailFetchTop(window.localStorage.getItem(EMAIL_FETCH_TOP_STORAGE_KEY));
            } catch (error) {
                return EMAIL_FETCH_TOP_DEFAULT;
            }
        }

        function persistEmailFetchTop(value) {
            const top = clampEmailFetchTop(value);
            const input = document.getElementById('emailFetchTopInput');
            if (input) {
                input.value = String(top);
            }
            try {
                window.localStorage.setItem(EMAIL_FETCH_TOP_STORAGE_KEY, String(top));
            } catch (error) {
                // ignore quota / private mode
            }
            const refreshBtn = document.querySelector('.refresh-btn');
            if (refreshBtn && !refreshBtn.classList.contains('spinning')) {
                refreshBtn.title = `获取最近 ${top} 封`;
            }
            return top;
        }

        function initEmailFetchTopInput() {
            const input = document.getElementById('emailFetchTopInput');
            if (!input || input.dataset.bound === 'true') {
                return;
            }
            input.dataset.bound = 'true';
            let stored = EMAIL_FETCH_TOP_DEFAULT;
            try {
                stored = clampEmailFetchTop(window.localStorage.getItem(EMAIL_FETCH_TOP_STORAGE_KEY));
            } catch (error) {
                stored = EMAIL_FETCH_TOP_DEFAULT;
            }
            input.value = String(stored);
            persistEmailFetchTop(stored);
            const commit = () => persistEmailFetchTop(input.value);
            input.addEventListener('change', commit);
            input.addEventListener('blur', commit);
            input.addEventListener('keydown', event => {
                if (event.key === 'Enter') {
                    event.preventDefault();
                    persistEmailFetchTop(input.value);
                    refreshEmails();
                }
            });
        }

        async function fetchRecentEmails() {
            if (isFetchingRecentEmails) {
                return;
            }
            if (isTempEmailGroup) {
                showToast('临时邮箱请使用普通刷新', 'warning');
                return;
            }
            if (!currentAccount && !isAggregatedInboxMode()) {
                showToast('请先选择一个邮箱账号', 'error');
                return;
            }

            const fetchTop = persistEmailFetchTop(getEmailFetchTop());
            const runSeq = mailboxViewSeq;
            const context = {
                ...getCurrentMailboxContext(),
                viewSeq: runSeq,
                groupId: typeof aggregatedInboxGroupId !== 'undefined'
                    ? (aggregatedInboxGroupId || currentGroupId)
                    : '',
                groupName: document.getElementById('currentGroupName')?.textContent || ''
            };
            const stillSameView = () => runSeq === mailboxViewSeq && isCurrentMailboxContext(context);
            const manualProgress = typeof startManualMailProgress === 'function'
                ? startManualMailProgress(context, fetchTop, EMAIL_FETCH_PAGE_SIZE)
                : null;
            isFetchingRecentEmails = true;
            setEmailListLoadingState(true);
            setMailSyncStatus('');
            const aggregated = context.aggregated === true;
            const account = aggregated ? AGGREGATED_INBOX_ACCOUNT_KEY : context.account;
            const cacheAccountKey = aggregated ? getAggregatedInboxCacheAccountKey() : context.account;
            const cacheKey = `${cacheAccountKey}_${context.folder}`;
            if (typeof invalidateEmailListCache === 'function') {
                invalidateEmailListCache(cacheAccountKey, context.folder);
            }

            try {
                let skip = 0;
                let pageIndex = 0;
                const receivedIds = new Set();
                let moreAvailable = false;
                while (skip < fetchTop) {
                    const pageTop = Math.min(EMAIL_FETCH_PAGE_SIZE, fetchTop - skip);
                    const progressId = manualProgress?.beginPage(pageIndex + 1);
                    const data = await fetchRemoteEmails(account, cacheKey, {
                        progressId,
                        onProgress: progress => manualProgress?.updateSnapshot(progress),
                        onResult: result => manualProgress?.recordResult(result),
                        folder: context.folder,
                        groupId: context.groupId,
                        aggregated,
                        skip,
                        top: pageTop,
                        keyword: '',
                        mergeWithCurrentList: pageIndex > 0,
                        keepSyncStatus: true,
                        method: aggregated ? 'aggregated' : undefined,
                        context
                    });
                    if (!data || data.success !== true) {
                        manualProgress?.finish('failed', '获取失败，请查看错误详情后重试');
                        return;
                    }
                    (data.emails || []).forEach(item => receivedIds.add(
                        `${item.account_email || context.account}:${item.folder || context.folder}:${item.id_mode || ''}:${item.id}`
                    ));
                    manualProgress?.applyResponse(data, receivedIds.size);
                    moreAvailable = data.has_more === true;
                    if (data.partial) {
                        const details = aggregated
                            ? buildAggregatedFetchErrorDetails(data)
                            : (data.details || {});
                        window._lastFetchErrorDetails = details;
                        const message = '邮件未完整获取，部分文件夹或账号失败，请查看错误详情';
                        if (stillSameView()) {
                            showToast(message, 'warning');
                            showEmailFetchErrorModal(details);
                        }
                        manualProgress?.finish('partial', message);
                        return;
                    }
                    pageIndex += 1;
                    skip += pageTop;
                    if (data.has_more !== true || receivedIds.size >= fetchTop) {
                        break;
                    }
                }
                const reachedCap = receivedIds.size >= fetchTop && moreAvailable;
                const message = reachedCap
                    ? `已获取最近 ${receivedIds.size} 封`
                    : `已获取 ${receivedIds.size} 封邮件`;
                if (stillSameView()) {
                    showToast(message);
                }
                manualProgress?.finish('completed', message);
            } catch (error) {
                manualProgress?.recordResult({ success: false, details: { browser: buildBrowserMailFetchError(error) } });
                manualProgress?.finish('failed', getFetchErrorMessage(error));
                if (stillSameView()) {
                    const details = { browser: buildBrowserMailFetchError(error) };
                    const message = getFetchErrorMessage(error);
                    window._lastFetchErrorDetails = details;
                    showToast(message, 'error');
                    showEmailFetchErrorModal(details);
                }
            } finally {
                if (runSeq === mailboxViewSeq) {
                    isFetchingRecentEmails = false;
                    setEmailListLoadingState(false);
                }
            }
        }

        // 刷新邮件
        function refreshEmails() {
            if (currentAccount) {
                if (isTempEmailGroup) {
                    if (currentMethod === 'cloudflare-admin') {
                        loadCloudflareGlobalMessages();
                    } else {
                        loadTempEmailMessages(currentAccount);
                    }
                } else {
                    void fetchRecentEmails();
                }
            } else {
                showToast('请先选择一个邮箱账号', 'error');
            }
        }

        function copyTextToClipboard(text, successMessage = '内容已复制') {
            const fallbackCopy = () => {
                const textarea = document.createElement('textarea');
                textarea.value = text;
                document.body.appendChild(textarea);
                textarea.select();
                document.execCommand('copy');
                document.body.removeChild(textarea);
                showToast(successMessage, 'success');
            };

            if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
                return navigator.clipboard.writeText(text).then(() => {
                    showToast(successMessage, 'success');
                }).catch(() => {
                    fallbackCopy();
                });
            }

            fallbackCopy();
            return Promise.resolve();
        }

        // 复制邮箱地址
        function copyEmail(email) {
            copyTextToClipboard(email, '邮箱地址已复制');
        }

        // 复制当前邮箱
        function copyCurrentEmail() {
            const emailElement = document.getElementById('currentAccountEmail');
            if (emailElement && emailElement.textContent) {
                const email = emailElement.textContent.replace(' (临时)', '').trim();
                copyEmail(email);
            }
        }

        // 退出登录
        async function logout() {
            if (await showConfirmModal('确定要退出登录吗？', { title: '退出登录', confirmText: '确认退出', danger: false })) {
                window.location.href = '/logout';
            }
        }

        // ==================== 单个邮箱导出全部邮件 ====================

        let mailboxExportEmail = '';
        let mailboxExportJobId = '';
        let mailboxExportJobEmail = '';
        let mailboxExportFilename = '';
        let mailboxExportPollTimer = null;
        let mailboxExportPollErrors = 0;
        let mailboxExportAutoDownloaded = false;
        let mailboxExportStarting = false;

        function canExportCurrentMailbox() {
            return Boolean(currentAccount)
                && !isTempEmailGroup
                && !isAggregatedInboxMode()
                && currentMethod !== 'cloudflare-admin'
                && currentMethod !== 'gptmail';
        }

        function syncMailboxExportButton() {
            const button = document.getElementById('exportMailboxEmailsBtn');
            if (!button) {
                return;
            }
            const visible = canExportCurrentMailbox();
            button.hidden = !visible;
            button.style.display = visible ? 'inline-flex' : 'none';
        }

        function mailboxExportFolderLabel() {
            if (typeof getFolderDisplayName === 'function') {
                return getFolderDisplayName(currentFolder || 'all');
            }
            return currentFolder === 'all' ? '全部邮件' : (currentFolder || '当前文件夹');
        }

        function stopMailboxExportPoll() {
            if (mailboxExportPollTimer) {
                clearTimeout(mailboxExportPollTimer);
                mailboxExportPollTimer = null;
            }
        }

        function formatMailboxExportProgress(job) {
            const completed = Number(job?.completed) || 0;
            const total = Number(job?.total) || 0;
            const folder = job?.current_folder ? ` · ${job.current_folder}` : '';
            if (job?.status === 'pending') {
                return '正在准备导出...';
            }
            if (job?.status === 'running') {
                if (total > 0) {
                    return `正在导出 ${completed}/${total}${folder}`;
                }
                return job?.message || '正在读取邮箱...';
            }
            if (job?.status === 'succeeded') {
                const failed = Number(job?.failed_count) > 0 ? `，${job.failed_count} 封失败` : '';
                const truncated = job?.truncated ? '，已达到单次上限' : '';
                return `已导出 ${completed} 封${failed}${truncated}`;
            }
            if (job?.status === 'cancelled') {
                return '导出已取消';
            }
            return job?.error || job?.message || '导出失败';
        }

        function renderMailboxExportActions(status) {
            const startBtn = document.getElementById('mailboxExportStartBtn');
            const stopBtn = document.getElementById('mailboxExportStopBtn');
            const downloadBtn = document.getElementById('mailboxExportDownloadBtn');
            const running = status === 'pending' || status === 'running' || mailboxExportStarting;
            if (startBtn) {
                startBtn.hidden = running;
                startBtn.disabled = running;
            }
            if (stopBtn) {
                stopBtn.hidden = !running;
            }
            if (downloadBtn) {
                downloadBtn.hidden = status !== 'succeeded';
            }
        }

        function setMailboxExportProgress(text, visible = true) {
            const progress = document.getElementById('mailboxExportProgress');
            if (!progress) {
                return;
            }
            progress.hidden = !visible;
            progress.textContent = text || '';
        }

        function showMailboxExportModal(email, options = {}) {
            const fromAccountMenu = Boolean(options.fromAccountMenu);
            const accountEmail = String(email || (!fromAccountMenu ? currentAccount : '') || '').trim();
            if (!accountEmail || accountEmail === AGGREGATED_INBOX_ACCOUNT_KEY) {
                showToast('请先选择一个普通邮箱', 'error');
                return;
            }
            if (!fromAccountMenu && !canExportCurrentMailbox()) {
                showToast('当前邮箱不支持导出全部邮件', 'error');
                return;
            }

            const sameJob = Boolean(mailboxExportJobId) && mailboxExportJobEmail === accountEmail;
            mailboxExportEmail = accountEmail;
            const accountEl = document.getElementById('mailboxExportAccount');
            if (accountEl) {
                accountEl.textContent = accountEmail;
            }
            const folderOption = document.getElementById('mailboxExportCurrentFolderOption');
            const folderLabel = document.getElementById('mailboxExportCurrentFolderLabel');
            const allowCurrentFolder = !fromAccountMenu && currentAccount === accountEmail && canExportCurrentMailbox();
            if (folderOption) {
                folderOption.hidden = !allowCurrentFolder;
            }
            if (folderLabel) {
                const name = mailboxExportFolderLabel();
                folderLabel.textContent = currentFolder === 'all'
                    ? '当前视图（收件箱和垃圾邮件）'
                    : `当前文件夹（${name}）`;
            }
            const mailboxRadio = document.querySelector('input[name="mailboxExportScope"][value="mailbox"]');
            if (mailboxRadio) {
                mailboxRadio.checked = true;
            }
            if (!sameJob) {
                setMailboxExportProgress('', false);
                renderMailboxExportActions('');
            }
            showModal('mailboxExportModal');
            if (sameJob) {
                pollMailboxExportJob();
            }
        }

        function hideMailboxExportModal() {
            hideModal('mailboxExportModal');
        }

        function buildMailboxExportPayload() {
            const selected = document.querySelector('input[name="mailboxExportScope"]:checked');
            const scope = selected ? selected.value : 'mailbox';
            const payload = { scope };
            if (scope !== 'folder') {
                return payload;
            }
            const query = typeof applyMailFolderParamsToSearch === 'function'
                ? applyMailFolderParamsToSearch(new URLSearchParams(), currentFolder || 'all')
                : new URLSearchParams({ folder: currentFolder || 'all' });
            const folder = query.get('folder');
            const folderId = query.get('folder_id');
            const mailbox = query.get('mailbox');
            if (folder) {
                payload.folder = folder;
            }
            if (folderId) {
                payload.folder_id = folderId;
            }
            if (mailbox) {
                payload.mailbox = mailbox;
            }
            if (!payload.folder && !payload.folder_id && !payload.mailbox) {
                payload.folder = currentFolder || 'all';
            }
            return payload;
        }

        function attachMailboxExportJob(jobId) {
            mailboxExportJobId = String(jobId || '');
            mailboxExportJobEmail = mailboxExportEmail;
            mailboxExportPollErrors = 0;
            mailboxExportAutoDownloaded = false;
            renderMailboxExportActions('running');
            setMailboxExportProgress('正在准备导出...', true);
            pollMailboxExportJob();
        }

        async function startMailboxExport() {
            if (!mailboxExportEmail || mailboxExportStarting) {
                return;
            }
            mailboxExportStarting = true;
            renderMailboxExportActions('running');
            setMailboxExportProgress('正在创建导出任务...', true);
            try {
                const response = await fetch(`/api/emails/${encodeURIComponent(mailboxExportEmail)}/export`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(buildMailboxExportPayload()),
                });
                const data = await response.json();
                if (response.status === 409 && data.job_id) {
                    attachMailboxExportJob(data.job_id);
                    showToast(data.error || '这个邮箱正在导出', 'info');
                    return;
                }
                if (!response.ok || !data.success || !data.job_id) {
                    handleApiError(data, '创建导出任务失败');
                    renderMailboxExportActions('');
                    setMailboxExportProgress(data.error || '创建导出任务失败', true);
                    return;
                }
                attachMailboxExportJob(data.job_id);
                if (data.filename) {
                    mailboxExportFilename = data.filename;
                }
            } catch (error) {
                showToast('创建导出任务失败', 'error');
                renderMailboxExportActions('');
                setMailboxExportProgress('创建导出任务失败', true);
            } finally {
                mailboxExportStarting = false;
            }
        }

        async function pollMailboxExportJob() {
            if (!mailboxExportJobId) {
                return;
            }
            stopMailboxExportPoll();
            try {
                const response = await fetch(`/api/emails/export-jobs/${encodeURIComponent(mailboxExportJobId)}`);
                const data = await response.json();
                if (!response.ok || !data.success) {
                    throw new Error(data.error || '读取导出进度失败');
                }
                mailboxExportPollErrors = 0;
                if (data.filename) {
                    mailboxExportFilename = data.filename;
                }
                const viewingThisJob = !mailboxExportEmail || mailboxExportEmail === mailboxExportJobEmail;
                if (viewingThisJob) {
                    setMailboxExportProgress(formatMailboxExportProgress(data), true);
                    renderMailboxExportActions(data.status);
                }
                if (data.status === 'pending' || data.status === 'running') {
                    mailboxExportPollTimer = setTimeout(pollMailboxExportJob, 1000);
                    return;
                }
                if (data.status === 'succeeded' && !mailboxExportAutoDownloaded) {
                    mailboxExportAutoDownloaded = true;
                    downloadMailboxExportZip();
                    showToast(formatMailboxExportProgress(data), 'success');
                } else if (data.status === 'failed') {
                    showToast(data.error || '导出失败', 'error');
                }
            } catch (error) {
                mailboxExportPollErrors += 1;
                if (mailboxExportPollErrors >= 5) {
                    setMailboxExportProgress('读取导出进度失败', true);
                    renderMailboxExportActions('');
                    showToast('读取导出进度失败', 'error');
                    return;
                }
                mailboxExportPollTimer = setTimeout(pollMailboxExportJob, 1500);
            }
        }

        function downloadMailboxExportZip() {
            if (!mailboxExportJobId) {
                return;
            }
            const link = document.createElement('a');
            link.href = `/api/emails/export-jobs/${encodeURIComponent(mailboxExportJobId)}/download`;
            link.download = mailboxExportFilename || 'mailbox-emails.zip';
            link.style.display = 'none';
            document.body.appendChild(link);
            link.click();
            link.remove();
        }

        async function cancelMailboxExport() {
            if (!mailboxExportJobId) {
                hideMailboxExportModal();
                return;
            }
            try {
                const response = await fetch(`/api/emails/export-jobs/${encodeURIComponent(mailboxExportJobId)}/cancel`, {
                    method: 'POST',
                });
                const data = await response.json();
                if (!response.ok || !data.success) {
                    handleApiError(data, '取消导出失败');
                    return;
                }
                setMailboxExportProgress('正在取消...', true);
                pollMailboxExportJob();
            } catch (error) {
                showToast('取消导出失败', 'error');
            }
        }

        syncRemoteImageToggle();
