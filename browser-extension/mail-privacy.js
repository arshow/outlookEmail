// Shared with the independently packaged browser extension (checked by the browser test).
(() => {
    'use strict';

    const views = new WeakMap();
    const tags = new Set((
        'a abbr address article aside b bdi bdo big blockquote br caption center cite code col colgroup ' +
        'dd del details div dl dt em figcaption figure font footer h1 h2 h3 h4 h5 h6 header hr i img ins ' +
        'kbd label li main mark ol p picture pre q s samp section small source span strike strong sub ' +
        'summary sup table tbody td th thead tfoot tr tt u ul wbr style'
    ).split(' '));
    const discardContents = new Set((
        'audio embed frame iframe link meta noembed noframes noscript object plaintext script select ' +
        'template textarea title video xmp'
    ).split(' '));
    const attributes = new Set((
        'align alt bgcolor border cellpadding cellspacing class color colspan dir face height id lang ' +
        'role rowspan size style title valign width'
    ).split(' '));
    const trackingKeys = /^(?:utm_(?:source|medium|campaign|term|content|id|source_platform|creative_format|marketing_tactic)|fbclid|gclid|dclid|msclkid|mc_cid|mc_eid)$/i;
    const functionalPath = /(?:^|[\/_.-])(?:orders?|checkouts?|payments?|unsubscribe|optout|opt-out|verify|verification|activate|auth|login|reset|confirm|signed)(?:$|[\/_.-])/i;
    const sensitiveKey = /(?:^x-(?:amz|goog)-|signature|token|credential|password|hmac|^(?:sig|key|key-pair-id|policy|expires|hash|auth|code|jwt|samlresponse)$)/i;

    function cleanLink(raw) {
        if (!raw || !/^(?:https?:)?\/\//i.test(raw)) return raw;
        let url;
        try { url = new URL(raw, document.baseURI); } catch { return raw; }
        if (functionalPath.test(url.pathname) || [...url.searchParams.keys()].some(key => sensitiveKey.test(key))) return raw;
        const hashAt = raw.indexOf('#');
        const beforeHash = hashAt < 0 ? raw : raw.slice(0, hashAt);
        const queryAt = beforeHash.indexOf('?');
        if (queryAt < 0) return raw;
        const parts = beforeHash.slice(queryAt + 1).split('&');
        const kept = parts.filter(part => {
            const key = part.split('=', 1)[0];
            try { return !trackingKeys.test(decodeURIComponent(key)); } catch { return true; }
        });
        if (kept.length === parts.length) return raw;
        return beforeHash.slice(0, queryAt) + (kept.length ? '?' + kept.join('&') : '') + (hashAt < 0 ? '' : raw.slice(hashAt));
    }

    function escapeAttribute(value) {
        return value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
    }

    function absoluteUrl(value, base = document.baseURI) {
        try {
            if (value.startsWith('//') && !/^https?:/i.test(base)) return new URL('https:' + value);
            return new URL(value, base);
        } catch {
            return null;
        }
    }

    function normalizeCid(value) {
        let cid = String(value || '').trim();
        try { cid = decodeURIComponent(cid); } catch { /* Keep the original content ID. */ }
        return cid.replace(/^<|>$/g, '').trim().toLowerCase();
    }

    function prepare(html, options, allowExternal, referencedInline) {
        // Content in a template is inert. Inspect it before any sanitizer or live document can load an image.
        const template = document.createElement('template');
        let originalBody;
        if (/<body\s/i.test(html)) {
            // Fragment parsing discards the body element, including its legacy background image.
            const envelope = template.content.ownerDocument.createElement('html');
            envelope.innerHTML = html;
            originalBody = envelope.querySelector(':scope > body');
            template.content.append(envelope);
        } else {
            template.innerHTML = html;
        }
        const baseHref = template.content.querySelector('base[href]')?.getAttribute('href')?.trim();
        const messageBase = baseHref && /^https?:\/\//i.test(baseHref) ? absoluteUrl(baseHref)?.href : null;
        const trusted = new Set();
        const imageSources = new Set(['data:']);
        const cidUrls = new Map();
        for (const [id, value] of options.inlineImagesByCid || []) {
            if (id && value) cidUrls.set(normalizeCid(id), value);
        }
        for (const value of [...(options.inlineImageUrls || []), ...cidUrls.values()]) {
            if (!value) continue;
            const url = absoluteUrl(value);
            if (!url || !['https:', 'http:', 'blob:'].includes(url.protocol)) continue;
            trusted.add(url.href);
        }
        let blocked = false;
        function imageUrl(value) {
            let raw = value.trim();
            if (/^cid:/i.test(raw)) raw = cidUrls.get(normalizeCid(raw.slice(4))) || '';
            // An extension can display authenticated attachments as local data in its isolated frame.
            if (options.inlineImageAliases?.has(raw)) raw = options.inlineImageAliases.get(raw) || '';
            if (/^data:image\/[\w.+-]+[;,]/i.test(raw)) return raw;
            if (!raw) return '';
            const local = absoluteUrl(raw);
            if (local && trusted.has(local.href)) {
                referencedInline?.add(local.href);
                const path = local.pathname.replace(/[;'\s]/g, char => encodeURIComponent(char).replace(/'/g, '%27'));
                imageSources.add(local.protocol === 'blob:' ? 'blob:' : local.origin + path);
                return local.href;
            }
            if (!messageBase && !/^(?:https?:)?\/\//i.test(raw)) {
                // 相对地址不出网。开关关闭时要能显示；拦截开启且策略已保留时也不能再删掉。
                if ((allowExternal || options.keepRelativeImages) && raw && !raw.includes('\\')
                    && !/^[a-z][a-z0-9+.-]*:/i.test(raw) && !raw.startsWith('//')) {
                    return raw;
                }
                return '';
            }
            const url = absoluteUrl(raw, messageBase || document.baseURI);
            if (!url || !['http:', 'https:'].includes(url.protocol)) return '';
            blocked = true;
            return allowExternal ? url.href : '';
        }

        // The URL of a srcset candidate can contain commas, notably in data images.
        function imageCandidates(raw) {
            const result = [];
            const candidates = /[^,\s][^\s]*\s*/g;
            let match;
            while ((match = candidates.exec(raw))) {
                const token = match[0].trimEnd();
                const endsWithComma = token.endsWith(',');
                const src = imageUrl(token.replace(/,+$/, ''));
                let descriptor = '';
                if (!endsWithComma) {
                    const end = raw.indexOf(',', candidates.lastIndex);
                    descriptor = raw.slice(candidates.lastIndex, end < 0 ? raw.length : end).trim();
                    candidates.lastIndex = end < 0 ? raw.length : end + 1;
                }
                if (src && (!descriptor || /^(?:\d+w|(?:\d+(?:\.\d+)?|\.\d+)x)$/.test(descriptor))) {
                    result.push(src + (descriptor ? ' ' + descriptor : ''));
                }
            }
            return result.join(', ');
        }

        function protectCss(css) {
            // Strip indirect image syntax and stylesheet imports. The frame CSP also covers CSS
            // resource types and syntax the browser understands beyond these presentation rules.
            if (/@import\b/i.test(css)) return '';
            if (!allowExternal && /image-set\(\s*["']|(?:^|[^-\w])image\s*\(|\\/i.test(css)) {
                blocked = true;
                return '';
            }
            return css.replace(/url\(\s*(?:"([^"]*)"|'([^']*)'|([^()'"]*))\s*\)/gi,
                (_match, double, single, unquoted) => {
                    const url = imageUrl(double ?? single ?? unquoted);
                    // An empty CSS URL can resolve to the document itself.
                    if (!url) return /image-set\(/i.test(css) ? 'url("data:,")' : 'none';
                    return 'url("' + url.replace(/["\\\r\n\f]/g, char => encodeURIComponent(char)) + '")';
                });
        }

        function protectDeclarations(style) {
            // CSSOM normalizes quoted image-set candidates and keeps unrelated declarations intact.
            for (const name of Array.from(style)) {
                const value = style.getPropertyValue(name);
                const safe = protectCss(value);
                if (!safe) style.removeProperty(name);
                else if (safe !== value) style.setProperty(name, safe, style.getPropertyPriority(name));
            }
        }

        function protectStylesheet(css) {
            if (typeof CSSStyleSheet === 'undefined' || !CSSStyleSheet.prototype.replaceSync) return protectCss(css);
            const sheet = new CSSStyleSheet();
            sheet.replaceSync(css);
            function cleanRules(rules) {
                for (const rule of rules) {
                    if (rule.style) protectDeclarations(rule.style);
                    if (rule.cssRules) cleanRules(rule.cssRules);
                }
            }
            cleanRules(sheet.cssRules);
            return Array.from(sheet.cssRules, rule => rule.cssText).join('\n');
        }

        let bodyAttributes = '';
        if (originalBody) {
            for (const name of ['background', 'style', 'dir', 'lang', 'class', 'id', 'bgcolor']) {
                let value = originalBody.getAttribute(name);
                if (!value) continue;
                if (name === 'background') value = imageUrl(value);
                if (name === 'style') {
                    protectDeclarations(originalBody.style);
                    value = originalBody.style.cssText;
                }
                if (value) bodyAttributes += ' ' + name + '="' + escapeAttribute(value) + '"';
            }
        }
        for (const el of template.content.querySelectorAll('*')) {
            const tag = el.localName;
            if (el.namespaceURI !== 'http://www.w3.org/1999/xhtml' || discardContents.has(tag)) {
                el.remove();
                continue;
            }
            if (!tags.has(tag)) {
                // Keep the readable contents of unfamiliar email layout wrappers.
                el.replaceWith(...el.childNodes);
                continue;
            }
            if (tag === 'style') el.textContent = protectStylesheet(el.textContent);
            for (const attr of Array.from(el.attributes)) {
                const name = attr.name.toLowerCase();
                const value = attr.value;
                let next = '';
                if ((name === 'src' && tag === 'img') || (name === 'background' && ['table', 'td', 'th', 'tr'].includes(tag))) {
                    next = imageUrl(value);
                } else if (name === 'srcset' && ['img', 'source'].includes(tag)) {
                    next = imageCandidates(value);
                } else if (name === 'href' && tag === 'a') {
                    const href = value.trim();
                    if (/^(?:mailto:|tel:|#)/i.test(href)) {
                        next = href;
                    } else if (href && (messageBase || /^(?:https?:)?\/\//i.test(href))) {
                        const url = absoluteUrl(href, messageBase || document.baseURI);
                        if (url && ['http:', 'https:'].includes(url.protocol)) {
                            next = cleanLink(/^https?:\/\//i.test(href) ? href : url.href);
                        }
                    }
                } else if (name === 'style') {
                    protectDeclarations(el.style);
                    continue;
                } else if (attributes.has(name) || (['img', 'source'].includes(tag) && ['sizes', 'media', 'type'].includes(name))) {
                    continue;
                }
                if (next) el.setAttribute(name, next);
                else el.removeAttribute(name);
            }
        }
        // Sanitize only after stripping remote URLs. No active email markup is attached to the parent.
        if (options.sanitize) template.innerHTML = options.sanitize(template.innerHTML);
        for (const link of template.content.querySelectorAll('a[href]')) {
            if (!link.getAttribute('href').startsWith('#')) {
                link.setAttribute('target', '_blank');
                link.setAttribute('rel', 'noopener noreferrer');
            }
        }
        const body = template.innerHTML;
        if (allowExternal) {
            imageSources.add('https:');
            imageSources.add('http:');
        }
        if (options.keepRelativeImages) imageSources.add("'self'");
        const policy = "default-src 'none'; img-src " + [...imageSources].join(' ') +
            "; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'";
        const srcdoc = '<!doctype html><html><head><meta charset="utf-8">' +
            '<meta http-equiv="Content-Security-Policy" content="' + escapeAttribute(policy) + '">' +
            '<meta name="referrer" content="no-referrer"><style>' + (options.style || '') +
            '</style></head><body' + bodyAttributes + '>' + body + '</body></html>';
        return { srcdoc, blocked };
    }

    function render(frame, view) {
        const { srcdoc, blocked } = prepare(view.html, view.options, view.allowExternal);
        if (view.notice) view.notice.remove();
        view.notice = null;
        if (blocked && !view.allowExternal && !view.suppressNotice) {
            const notice = document.createElement('div');
            notice.className = 'mail-privacy-notice';
            notice.style.cssText = 'display:flex;align-items:center;flex-wrap:wrap;gap:.6em;padding:.5em 0;font-size:.9em;';
            const button = document.createElement('button');
            button.type = 'button';
            button.textContent = '仅本次加载';
            notice.append('已阻止外部图片。加载可能让发件人知道你已阅读。', button);
            button.addEventListener('click', () => {
                view.allowExternal = true;
                render(frame, view);
            }, { once: true });
            frame.before(notice);
            view.notice = notice;
        }
        frame.referrerPolicy = 'no-referrer';
        if (!view.allowExternal) {
            frame.srcdoc = srcdoc;
            return;
        }
        // CSS image requests inside srcdoc can send the reader's origin even with no-referrer.
        // A local blob document keeps that origin out of requests after the reader opts in.
        const documentUrl = URL.createObjectURL(new Blob([srcdoc], { type: 'text/html' }));
        function releaseDocumentUrl() {
            clearTimeout(cleanupTimer);
            frame.removeEventListener('load', releaseDocumentUrl);
            URL.revokeObjectURL(documentUrl);
        }
        // Browsers may omit load when the reader closes the message during navigation.
        const cleanupTimer = setTimeout(releaseDocumentUrl, 60000);
        frame.addEventListener('load', releaseDocumentUrl, { once: true });
        frame.src = documentUrl;
        frame.removeAttribute('srcdoc');
    }

    function mount(frame, html, options = {}) {
        views.get(frame)?.notice?.remove();
        const view = {
            html: String(html || ''),
            options,
            allowExternal: options.allowExternal === true,
            suppressNotice: options.suppressNotice === true,
            notice: null,
        };
        views.set(frame, view);
        render(frame, view);
    }

    function cloneView(source, frame) {
        const original = views.get(source);
        if (!original) return;
        const view = { ...original, notice: null };
        views.set(frame, view);
        render(frame, view);
    }

    function referencedInlineImages(html, options) {
        const urls = new Set();
        prepare(html, options, false, urls);
        return urls;
    }

    globalThis.MailPrivacy = { mount, cloneView, cleanLink, referencedInlineImages };
})();
