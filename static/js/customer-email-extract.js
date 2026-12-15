(function (root, factory) {
    const api = factory();
    if (typeof module === 'object' && module.exports) {
        module.exports = api;
    }
    if (root) {
        root.CustomerEmailExtract = api;
    }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
    const EMAIL_RE = /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi;
    const FILE_TLDS = new Set([
        'png', 'jpg', 'jpeg', 'gif', 'webp', 'svg', 'css', 'js', 'ico',
        'pdf', 'zip', 'html', 'htm', 'xml', 'json', 'mp4', 'mp3'
    ]);
    const AUTOMATED_LOCAL = /^(?:no[-_.]?reply|do[-_.]?not[-_.]?reply|donotreply|mailer-daemon|postmaster|notifications?|bounce|auto[-_.]?reply|newsletter|daemon|mailer)$/i;
    const LABEL_RE = /e-?mail(?:\s*address)?|邮箱|邮件地址|联系/i;
    const OR_RE = /\b(?:or|或)\b\s*$/i;
    const SOURCE_RANK = {
        labeled: 0,
        reply_to: 1,
        from: 2,
        body: 3,
        quoted_from: 4,
    };

    function normalizeAddress(value) {
        const match = String(value || '').match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
        return match ? match[0].toLowerCase() : '';
    }

    function isBlockedCustomerAddress(value) {
        const address = normalizeAddress(value);
        if (!address || address.includes('*')) return true;
        const parts = address.split('@');
        if (parts.length !== 2) return true;
        const local = parts[0];
        const domain = parts[1];
        if (!local || !domain || local.length < 2) return true;
        if (AUTOMATED_LOCAL.test(local)) return true;
        const tld = domain.split('.').pop();
        if (FILE_TLDS.has(tld)) return true;
        if (/(?:^|\.)shopify\.com$/.test(domain)) return true;
        if (/(?:^|\.)shopifyemail\.com$/.test(domain)) return true;
        if (/(?:^|\.)prod\.outlook\.com$/.test(domain)) return true;
        if (domain === 'mail.gmail.com') return true;
        if (domain === 'accountprotection.microsoft.com') return true;
        if (domain === 'communication.microsoft.com') return true;
        if (/^store(?:\+|%2b)/i.test(local) && /shopify/.test(domain)) return true;
        return false;
    }

    function htmlToText(value) {
        let text = String(value || '');
        text = text.replace(/<br\s*\/?>/gi, '\n');
        text = text.replace(/<\/(?:p|div|tr|li|h[1-6]|blockquote)>/gi, '\n');
        text = text.replace(/<(?:script|style)[^>]*>[\s\S]*?<\/(?:script|style)>/gi, ' ');
        text = text.replace(/<[^>]+>/g, ' ');
        text = text
            .replace(/&nbsp;/gi, ' ')
            .replace(/&amp;/gi, '&')
            .replace(/&#64;|&#x40;/gi, '@')
            .replace(/&#39;|&apos;/gi, "'")
            .replace(/&lt;/gi, '<')
            .replace(/&gt;/gi, '>');
        text = text.replace(/[ \t]+\n/g, '\n').replace(/[ \t]{2,}/g, ' ');
        return text;
    }

    function splitLatestMessage(text) {
        const markers = [
            /\n-{5,}\s*Original Message\s*-{5,}/i,
            /\nOn [^\n]{0,240}wrote:\s*/i,
            /\n_{8,}\n/,
            /\n发件人[:：]/,
        ];
        let cut = text.length;
        markers.forEach(pattern => {
            const match = pattern.exec(text);
            if (match && match.index < cut) cut = match.index;
        });
        return {
            latest: text.slice(0, cut),
            quoted: text.slice(cut),
        };
    }

    function isLabeledAt(text, index) {
        const before = text.slice(Math.max(0, index - 80), index);
        if (LABEL_RE.test(before)) return true;
        return OR_RE.test(before.slice(-16));
    }

    function findEmails(text) {
        const results = [];
        const pattern = new RegExp(EMAIL_RE.source, 'gi');
        let match;
        while ((match = pattern.exec(text))) {
            const prev = match.index > 0 ? text.charAt(match.index - 1) : '';
            if (prev === '*') continue;
            const address = match[0].toLowerCase().replace(/[.,;:)]+$/, '');
            if (!address || isBlockedCustomerAddress(address)) continue;
            results.push({ address, index: match.index });
        }
        return results;
    }

    function collectCustomerEmails(input) {
        const source = input || {};
        const text = htmlToText(source.body || '');
        const parts = splitLatestMessage(text);
        const excluded = new Set(
            (source.accountEmails || [])
                .map(normalizeAddress)
                .filter(address => address && !isBlockedCustomerAddress(address))
        );
        (source.accountEmails || []).forEach(item => {
            const address = normalizeAddress(item);
            if (address) excluded.add(address);
        });
        const found = new Map();

        function add(address, sourceName, index, labeled) {
            const normalized = normalizeAddress(address);
            if (!normalized || excluded.has(normalized) || isBlockedCustomerAddress(normalized)) return;
            const name = labeled ? 'labeled' : sourceName;
            const rank = SOURCE_RANK[name];
            const previous = found.get(normalized);
            if (previous && (previous.rank < rank || (previous.rank === rank && previous.index <= index))) {
                return;
            }
            found.set(normalized, {
                address: normalized,
                source: name,
                labeled: name === 'labeled',
                index,
                rank,
            });
        }

        findEmails(text).forEach(item => {
            if (isLabeledAt(text, item.index)) {
                add(item.address, 'body', item.index, true);
            }
        });
        findEmails(parts.latest).forEach(item => {
            if (!isLabeledAt(text, item.index)) {
                add(item.address, 'body', item.index, false);
            }
        });
        findEmails(parts.quoted).forEach(item => {
            const before = parts.quoted.slice(Math.max(0, item.index - 80), item.index);
            if (/(?:^|\n)\s*from:\s*(?:[^<\n]{0,60}<)?\s*$/i.test(before)) {
                add(item.address, 'quoted_from', item.index, false);
            }
        });
        add(source.replyTo, 'reply_to', -1, false);
        add(source.from, 'from', -1, false);

        return Array.from(found.values())
            .sort((left, right) => left.rank - right.rank || left.index - right.index)
            .map(item => ({
                address: item.address,
                source: item.source,
                labeled: item.labeled,
            }));
    }

    function chooseReplyRecipients(input) {
        const candidates = collectCustomerEmails(input);
        const labeled = candidates.filter(item => item.labeled);
        if (labeled.length) {
            return { to: labeled.map(item => item.address), candidates };
        }
        const header = candidates.find(item => item.source === 'reply_to' || item.source === 'from');
        if (header) {
            return { to: [header.address], candidates };
        }
        const body = candidates.filter(item => item.source === 'body');
        if (body.length) {
            return { to: body.map(item => item.address), candidates };
        }
        const quoted = candidates.find(item => item.source === 'quoted_from');
        return { to: quoted ? [quoted.address] : [], candidates };
    }

    return {
        collectCustomerEmails,
        chooseReplyRecipients,
        isBlockedCustomerAddress,
        normalizeAddress,
    };
});
