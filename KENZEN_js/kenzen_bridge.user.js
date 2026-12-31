// ==UserScript==
// @name         KENZEN SeaArt Helper - Direct Prompt Bridge
// @name:ja      KENZEN SeaArt Helper - プロンプト直接転送ブリッジ
// @namespace    https://dsblog.biz/
// @version      5.4.1
// @description  Receives Positive & Negative prompts directly from KENZEN SeaArt Helper (127.0.0.1:17865) and injects them into Stable Diffusion WebUI (A1111/Forge/reForge/SD.Next) or SeaArt.
// @description:ja KENZEN SeaArt Helper（127.0.0.1:17865）からポジティブ＆ネガティブプロンプトを受信し、Stable Diffusion WebUI（A1111/Forge等）およびSeaArtの入力欄へ一発で直接流し込みます。
// @author       Tomohito Fujikawa
// @match        http://127.0.0.1:7860/*
// @match        http://localhost:7860/*
// @match        http://127.0.0.1:7861/*
// @match        http://localhost:7861/*
// @match        http://127.0.0.1:7862/*
// @match        http://localhost:7862/*
// @match        http://127.0.0.1:7863/*
// @match        http://localhost:7863/*
// @match        https://www.seaart.ai/*
// @match        https://seaart.ai/*
// @match        https://www.seaart.me/*
// @match        https://seaart.me/*
// @grant        GM_xmlhttpRequest
// @grant        GM.xmlHttpRequest
// @grant        unsafeWindow
// @connect      127.0.0.1
// @connect      localhost
// @run-at       document-idle
// ==/UserScript==

(function () {
    'use strict';

    // Prevent double initialization
    if (window.__KENZEN_BRIDGE_LOADED__) return;
    window.__KENZEN_BRIDGE_LOADED__ = true;

    const BRIDGE_BASE = 'http://127.0.0.1:17865';
    const DEBUG_MODE = false; // Set to true to always show developer diagnostic menu & [DEBUG] badge (or Shift+Click the KENZEN badge)
    const POLL_CONNECTED_MS = 700;
    const POLL_HIDDEN_MS = 3000;
    const POLL_DISCONNECTED_MS = 2500;

    const STORAGE_POS_SEL = 'kenzen_bridge_pos_selector_v1';
    const STORAGE_NEG_SEL = 'kenzen_bridge_neg_selector_v1';
    const EDITABLE_SELECTOR = 'textarea, [contenteditable="true"], [contenteditable="plaintext-only"], [contenteditable=""]';

    let lastSessionId = null;
    let lastSeq = null;
    let isConnected = false;
    let isPolling = false;
    let pollTimer = null;
    let customPosEl = null;
    let customNegEl = null;
    let pickMode = null; // 'positive' | 'negative' | null
    let menuOpen = false;
    let activeGuardCancel = null;
    let pendingSwapCancel = null;
    let applyGeneration = 0;
    let lastApplyTrace = '(no transfer yet)';

    function sleep(ms) {
        return new Promise((resolve) => setTimeout(resolve, ms));
    }

    function buildCssPath(el) {
        if (!el || el.nodeType !== 1) return '';
        if (el.id && /^[A-Za-z_][A-Za-z0-9_\-:]*$/.test(el.id)) {
            return '#' + CSS.escape(el.id);
        }
        const parts = [];
        let cur = el;
        for (let depth = 0; depth < 6 && cur && cur.nodeType === 1 && cur !== document.body; depth++) {
            let seg = cur.tagName.toLowerCase();
            if (cur.id && /^[A-Za-z_][A-Za-z0-9_\-:]*$/.test(cur.id)) {
                parts.unshift('#' + CSS.escape(cur.id));
                break;
            }
            const parent = cur.parentElement;
            if (parent) {
                const sameTag = Array.from(parent.children).filter((c) => c.tagName === cur.tagName);
                if (sameTag.length > 1) {
                    const idx = sameTag.indexOf(cur) + 1;
                    seg += `:nth-of-type(${idx})`;
                }
            }
            parts.unshift(seg);
            cur = parent;
        }
        return parts.join(' > ');
    }

    function resolveSavedSelector(storageKey) {
        try {
            const sel = localStorage.getItem(storageKey);
            if (!sel) return null;
            const found = queryAllDeep(sel).find(isVisible);
            return found || null;
        } catch (_) {
            return null;
        }
    }

    const gmRequest =
        typeof GM_xmlhttpRequest === 'function'
            ? GM_xmlhttpRequest
            : (typeof GM !== 'undefined' && typeof GM.xmlHttpRequest === 'function'
                ? GM.xmlHttpRequest.bind(GM)
                : null);

    function httpRequest(method, url, bodyObj) {
        return new Promise((resolve, reject) => {
            const payload = bodyObj !== undefined ? JSON.stringify(bodyObj) : undefined;
            if (gmRequest) {
                gmRequest({
                    method,
                    url,
                    headers: payload ? { 'Content-Type': 'application/json' } : {},
                    data: payload,
                    timeout: 2000,
                    onload: (res) => {
                        if (res.status >= 200 && res.status < 300) {
                            try {
                                resolve(JSON.parse(res.responseText || '{}'));
                            } catch (e) {
                                resolve({});
                            }
                        } else {
                            reject(new Error('HTTP ' + res.status));
                        }
                    },
                    onerror: () => reject(new Error('Network error')),
                    ontimeout: () => reject(new Error('Timeout')),
                });
            } else {
                // Fallback if running without GM_xmlhttpRequest
                fetch(url, {
                    method,
                    headers: payload ? { 'Content-Type': 'application/json' } : {},
                    body: payload,
                    cache: 'no-store',
                })
                    .then((r) => (r.ok ? r.json() : Promise.reject(new Error('HTTP ' + r.status))))
                    .then(resolve)
                    .catch(reject);
            }
        });
    }

    // ==================== Site Detection & DOM Traversal ====================

    function detectSite() {
        const host = location.hostname.toLowerCase();
        if (host.includes('seaart.')) return 'SeaArt';
        return 'SD WebUI';
    }

    function getSiteKey() {
        return detectSite() === 'SeaArt' ? 'seaart' : 'sd-webui';
    }

    function isSeaArtGenerationPage() {
        if (detectSite() !== 'SeaArt') return true;
        const path = (location.pathname || '').toLowerCase();
        if (/\/(create|generate|studio|canvas|txt2img|img2img|workflow|draw)(\/|$)/.test(path)) {
            return true;
        }
        // Also allow if #easyGenerateInput or saved custom binding is present
        if (queryAllDeep('#easyGenerateInput').find(isVisible)) return true;
        if ((customPosEl && customPosEl.isConnected && isVisible(customPosEl)) || resolveSavedSelector(STORAGE_POS_SEL)) {
            return true;
        }
        return false;
    }

    function queryAllDeep(selector, root = document) {
        const results = [];
        const visited = new Set();

        function walk(node) {
            if (!node || visited.has(node)) return;
            visited.add(node);
            try {
                if (node.querySelectorAll) {
                    const matched = node.querySelectorAll(selector);
                    for (const el of matched) results.push(el);
                    const all = node.querySelectorAll('*');
                    for (const el of all) {
                        if (el.shadowRoot) walk(el.shadowRoot);
                    }
                }
            } catch (_) {
                // ignore cross-origin or restricted roots
            }
        }

        walk(root);
        return results;
    }

    function isVisible(el) {
        if (!el || !el.isConnected) return false;
        const style = window.getComputedStyle(el);
        if (style.display === 'none' || style.visibility === 'hidden' || parseFloat(style.opacity) === 0) {
            return false;
        }
        const rect = el.getBoundingClientRect();
        return rect.width > 10 && rect.height > 10;
    }

    function findSDWebUIFields() {
        const txt2imgTab = queryAllDeep('#tab_txt2img')[0] || null;
        const img2imgTab = queryAllDeep('#tab_img2img')[0] || null;

        // If standard A1111/Forge/reForge tabs exist, require txt2img or img2img to be actively visible.
        // When user is on Extras / PNG Info / Settings / etc., abort cleanly instead of overwriting hidden txt2img.
        if (txt2imgTab || img2imgTab) {
            const txtVisible = Boolean(txt2imgTab && isVisible(txt2imgTab));
            const imgVisible = Boolean(img2imgTab && isVisible(img2imgTab));
            if (!txtVisible && !imgVisible) {
                return { pos: null, neg: null, inactiveTab: true };
            }
            const prefix = imgVisible ? 'img2img' : 'txt2img';
            const pos = queryAllDeep(`#${prefix}_prompt textarea`).find(isVisible) ||
                        queryAllDeep(`#${prefix}_prompt textarea`)[0] || null;
            let neg = queryAllDeep(`#${prefix}_neg_prompt textarea`).find(isVisible) ||
                      queryAllDeep(`#${prefix}_neg_prompt textarea`)[0] || null;
            if (neg === pos) neg = null;
            return { pos, neg, inactiveTab: false };
        }

        // Fallback for non-standard WebUI forks without #tab_txt2img / #tab_img2img
        // Uses global multilingual keywords + structural order fallback (1st visible = Pos, 2nd = Neg)
        const negHints = [
            'negative', 'neg_prompt', 'neg-prompt', 'undesired',
            'ネガティブ', '负面', '負面', '反向', '네거티브', '부정',
            'negativo', 'négatif', 'negatif', 'negativ', 'негатив'
        ];
        const posHints = [
            'prompt', 'positive', 'プロンプト', 'ポジティブ',
            '提示词', '提示詞', '正面', '프롬프트', '긍정', 'подсказк'
        ];
        let pos = null;
        let neg = null;
        const textareas = queryAllDeep('textarea').filter(isVisible);
        for (const ta of textareas) {
            const ph = (ta.getAttribute('placeholder') || '').toLowerCase();
            const aria = (ta.getAttribute('aria-label') || '').toLowerCase();
            const combined = ph + ' ' + aria;
            if (!neg && negHints.some((k) => combined.includes(k))) {
                neg = ta;
            } else if (!pos && posHints.some((k) => combined.includes(k))) {
                pos = ta;
            }
        }
        if (!pos && textareas.length >= 1) {
            pos = textareas.find((t) => t !== neg) || textareas[0];
        }
        if (!neg && textareas.length >= 2) {
            neg = textareas.find((t) => t !== pos) || null;
        }
        return { pos, neg, inactiveTab: false };
    }

    function getOwnElementText(el) {
        return [
            el.getAttribute('placeholder') || '',
            el.getAttribute('aria-label') || '',
            el.getAttribute('id') || '',
            el.getAttribute('name') || '',
            el.getAttribute('data-placeholder') || '',
            el.className && typeof el.className === 'string' ? el.className : '',
        ].join(' ').toLowerCase();
    }

    function getWrapperContextText(el) {
        const parts = [];
        // Inspect ONLY dedicated ancestors containing this single input (never cross into shared panels)
        let cur = el;
        for (let i = 0; i < 5 && cur && cur.parentElement; i++) {
            const parent = cur.parentElement;
            const visibleInputsInParent = parent.querySelectorAll
                ? Array.from(parent.querySelectorAll(EDITABLE_SELECTOR)).filter(isVisible).length
                : 0;
            if (visibleInputsInParent > 1) {
                break;
            }
            const prev = cur.previousElementSibling;
            if (prev && prev.textContent) {
                const txt = prev.textContent.trim();
                if (txt && txt.length < 80) parts.push(txt);
            }
            if (parent.querySelectorAll) {
                const labels = parent.querySelectorAll('label, h1, h2, h3, h4, h5, [class*="title" i], [class*="label" i], [class*="header" i]');
                for (const lb of labels) {
                    const txt = (lb.textContent || '').trim();
                    if (txt && txt.length < 80) parts.push(txt);
                }
            }
            const cls = parent.className && typeof parent.className === 'string' ? parent.className : '';
            if (cls) parts.push(cls);
            const pid = parent.getAttribute('id') || '';
            if (pid) parts.push(pid);
            cur = parent;
        }
        return parts.join(' ').toLowerCase();
    }

    function findSeaArtFields() {
        const candidates = queryAllDeep(EDITABLE_SELECTOR).filter((el) => {
            if (!isVisible(el)) return false;
            if (el.closest('#kenzen-bridge-root')) return false;
            // Exclude unrelated SeaArt AI Skill / Agent chat editor
            if (el.classList && el.classList.contains('rich-text-skill-editor')) return false;
            if (el.closest && el.closest('.rich-text-skill-editor')) return false;
            const role = (el.getAttribute('role') || '').toLowerCase();
            if (role === 'searchbox') return false;
            // Allow 1-line auto-resizing Element Plus textareas (e.g. #easyGenerateInput is 1100x18)
            const rect = el.getBoundingClientRect();
            if (rect.width < 80 || rect.height < 12) return false;
            return true;
        });

        // Global multilingual keywords (EN, JA, ZH-CN, ZH-TW, KO, ES, FR, DE, PT, RU)
        const negKeywords = [
            // English & technical IDs
            'negative', 'neg_prompt', 'neg-prompt', 'negprompt', 'undesired', 'exclude', 'avoid',
            'do not', "don't", 'without', 'unwanted', 'not want', 'omit',
            // Japanese
            'ネガティブ', '除外', '不要', '避け', '排除', '禁止',
            'したくない', '含めない', '含めたくない', '表示しない', '描かない', '生成しない', '出さない',
            // Chinese (Simplified & Traditional)
            '负面', '負面', '反向', '排除', '不想', '不要', '避免', '不希望', '不包含', '不想要',
            // Korean
            '네거티브', '부정', '제외', '원하지', '피하', '불필요', '제거',
            // Spanish / Portuguese / French / German / Russian
            'negativo', 'excluir', 'evitar', 'no incluir', 'no deseado', 'indesejado',
            'négatif', 'negatif', 'exclure', 'éviter', 'indésirable',
            'negativ', 'ausschließen', 'vermeiden', 'unerwünscht',
            'негатив', 'исключить', 'избегать', 'нежелательн'
        ];
        const posKeywords = [
            // English
            'positive', 'prompt', 'what do you want to create', 'describe', 'imagine', 'create',
            // Japanese
            'ポジティブ', 'プロンプト', '何を創造したい', '想像', '描写', '生成したい', 'クリエイト',
            // Chinese (Simplified & Traditional)
            '正面', '提示词', '提示詞', '想创作', '想創作', '描述',
            // Korean
            '긍정', '프롬프트', '무엇을 만들고', '설명',
            // European
            'positivo', 'positif', 'positiv', 'describir', 'décrire', 'beschreiben', 'опишите'
        ];

        // Priority 1 (100% language-independent): SeaArt's exact primary positive prompt textarea (#easyGenerateInput)
        const directPos = candidates.find((el) => el.id === 'easyGenerateInput') || null;

        const scored = candidates.map((el) => {
            const own = getOwnElementText(el);
            const wrap = getWrapperContextText(el);
            const ctx = own + ' ' + wrap;
            const ownNeg = negKeywords.some((k) => own.includes(k));
            const wrapNeg = negKeywords.some((k) => wrap.includes(k));
            const negScore = el === directPos ? 0 : (ownNeg ? 10 : 0) + (wrapNeg ? 5 : 0);
            const posMatch = el === directPos || posKeywords.some((k) => ctx.includes(k));
            const rect = el.getBoundingClientRect();
            const area = rect.width * rect.height;
            const isTextarea = el.tagName === 'TEXTAREA';
            return { el, own, wrap, ctx, negScore, posMatch, area, width: rect.width, top: rect.top, isTextarea };
        });

        const negCandidates = scored
            .filter((s) => s.negScore > 0 && s.el !== directPos)
            .sort((a, b) => b.negScore - a.negScore || b.width - a.width || b.area - a.area);
        let nonNegCandidates = scored.filter((s) => s.negScore === 0);

        let neg = negCandidates.length > 0 ? negCandidates[0].el : null;

        // Safety net: if every visible prompt box somehow inherited a negative keyword from a wrapper,
        // keep the highest-scoring one as Negative and treat the remaining box(es) as Positive candidates.
        if (nonNegCandidates.length === 0 && negCandidates.length >= 2) {
            nonNegCandidates = negCandidates.slice(1);
        }

        let pos = directPos;
        if (!pos && nonNegCandidates.length > 0) {
            const textareas = nonNegCandidates.filter((c) => c.isTextarea && c.el !== neg);
            const pool = textareas.length > 0 ? textareas : nonNegCandidates.filter((c) => c.el !== neg);
            // Sort by widest composer box first (then top-most if same width so Positive on top beats Negative below)
            pool.sort((a, b) => {
                if (Math.abs(b.width - a.width) > 40) return b.width - a.width;
                return a.top - b.top;
            });
            pos = pool.length > 0 ? pool[0].el : null;
        }

        // Language-agnostic structural fallback for SeaArt:
        // If UI is in an unrecognized language where Negative has no keyword match, check if there is
        // a wide <textarea> (width >= 300px, matching Positive width within ±40px) stacked directly below Positive.
        if (pos && !neg) {
            const posRect = pos.getBoundingClientRect();
            const stackedBelow = scored
                .filter((c) =>
                    c.isTextarea &&
                    c.el !== pos &&
                    c.width >= 300 &&
                    Math.abs(c.width - posRect.width) <= 40 &&
                    c.top > posRect.top + 8 &&
                    c.top < posRect.bottom + 260
                )
                .sort((a, b) => a.top - b.top);
            if (stackedBelow.length > 0) {
                neg = stackedBelow[0].el;
            }
        }

        return { pos, neg, scored };
    }

    function resolveTargetFields() {
        let pos = customPosEl && customPosEl.isConnected && isVisible(customPosEl) ? customPosEl : resolveSavedSelector(STORAGE_POS_SEL);
        let neg = customNegEl && customNegEl.isConnected && isVisible(customNegEl) ? customNegEl : resolveSavedSelector(STORAGE_NEG_SEL);
        let inactiveTab = false;

        if (pos && neg && pos === neg) {
            neg = null;
        }

        if (!pos || !neg) {
            const auto = detectSite() === 'SeaArt' ? findSeaArtFields() : findSDWebUIFields();
            if (!pos) pos = auto.pos;
            if (!neg && auto.neg !== pos) neg = auto.neg;
            if (!pos && !neg && auto.inactiveTab) inactiveTab = true;
        }
        return { pos, neg, inactiveTab };
    }

    function buildDiagnosticReport() {
        const site = detectSite();
        const { pos, neg } = resolveTargetFields();
        const all = queryAllDeep(EDITABLE_SELECTOR).filter((el) => isVisible(el) && !el.closest('#kenzen-bridge-root'));
        const lines = [
            `[KENZEN Bridge Diagnostic] site=${site} url=${location.pathname} candidates=${all.length}`,
        ];
        all.forEach((el, idx) => {
            const rect = el.getBoundingClientRect();
            const roleTag = el === pos ? 'POS' : (el === neg ? 'NEG' : 'OTHER');
            const ph = (el.getAttribute('placeholder') || el.getAttribute('data-placeholder') || '').slice(0, 35);
            const val = readEditableValue(el);
            const ce = el.getAttribute('contenteditable');
            const cls = (typeof el.className === 'string' ? el.className : '').slice(0, 40);
            lines.push(
                `#${idx} [${roleTag}] <${el.tagName.toLowerCase()}> ce=${ce} ro=${Boolean(el.readOnly)} dis=${Boolean(el.disabled)} id="${el.id || ''}" class="${cls}" ph="${ph}" valLen=${val.length} ${Math.round(rect.width)}x${Math.round(rect.height)}`
            );
        });
        lines.push(`lastApply: ${lastApplyTrace}`);
        return lines.join('\n');
    }

    // ==================== Framework-Safe Injection ====================

    function readEditableValue(el) {
        if (!el) return '';
        if (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') {
            return (el.value || '').trim();
        }
        return (el.innerText || el.textContent || '').trim();
    }

    function dispatchActivationClicks(el) {
        if (!el) return;
        try {
            const wrapper = el.closest ? (el.closest('.el-textarea') || el.parentElement) : el.parentElement;
            if (wrapper && wrapper !== el) {
                wrapper.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
                wrapper.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true }));
                wrapper.click();
            }
            el.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, cancelable: true }));
            el.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            el.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, cancelable: true }));
            el.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true }));
            el.click();
            el.focus();
            // Explicitly dispatch focusin & focus so Vue @focus handlers fire even when browser window is unfocused in background
            el.dispatchEvent(new FocusEvent('focusin', { bubbles: true, cancelable: false }));
            el.dispatchEvent(new FocusEvent('focus', { bubbles: false, cancelable: false }));
        } catch (_) {
            try {
                el.click();
                el.focus();
                el.dispatchEvent(new FocusEvent('focusin', { bubbles: true }));
                el.dispatchEvent(new FocusEvent('focus', { bubbles: false }));
            } catch (__) {}
        }
    }

    function tryVue3ModelUpdate(el, text) {
        if (!el) return false;
        let updated = false;
        try {
            // In Tampermonkey sandbox, raw DOM expando properties like __vueParentComponent live on wrappedJSObject (Firefox) or element directly (Chromium)
            const rawEl = el.wrappedJSObject || el;
            let comp = rawEl.__vueParentComponent;
            for (let depth = 0; depth < 4 && comp; depth++) {
                if (typeof comp.emit === 'function') {
                    const hasModelProp = comp.props && ('modelValue' in comp.props);
                    if (hasModelProp) {
                        try {
                            comp.emit('update:modelValue', text);
                            comp.emit('input', text);
                            updated = true;
                        } catch (_) {}
                    }
                }
                if (comp.vnode && comp.vnode.props) {
                    const onUpd = comp.vnode.props['onUpdate:modelValue'];
                    if (typeof onUpd === 'function') {
                        try {
                            onUpd(text);
                            updated = true;
                        } catch (_) {}
                    } else if (Array.isArray(onUpd)) {
                        for (const fn of onUpd) {
                            if (typeof fn === 'function') {
                                try { fn(text); updated = true; } catch (_) {}
                            }
                        }
                    }
                }
                comp = comp.parent;
            }
        } catch (_) {}
        return updated;
    }

    function setEditableValue(el, text, useExecCommandFirst = false) {
        if (!el) return false;
        try {
            el.focus();

            if (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') {
                if (useExecCommandFirst && document.hasFocus()) {
                    try {
                        el.select();
                        document.execCommand('delete', false);
                        document.execCommand('insertText', false, text);
                        if (readEditableValue(el) === text.trim()) {
                            el.dispatchEvent(new Event('input', { bubbles: true }));
                            el.dispatchEvent(new Event('change', { bubbles: true }));
                            return true;
                        }
                    } catch (_) {
                        // continue to native setter
                    }
                }

                const proto =
                    el.tagName === 'TEXTAREA'
                        ? window.HTMLTextAreaElement.prototype
                        : window.HTMLInputElement.prototype;
                const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
                const prevVal = el.value;

                // Reset React's internal _valueTracker if present so controlled inputs detect overwrite
                if (el._valueTracker) {
                    el._valueTracker.setValue(prevVal === text ? '' : prevVal);
                }
                if (setter) {
                    setter.call(el, text);
                } else {
                    el.value = text;
                }
                try {
                    el.setSelectionRange(text.length, text.length);
                } catch (_) {
                    // ignore non-selectable input types
                }

                // Dispatch InputEvent('input') + change (Element Plus / Vue 3 / React / Gradio compatible)
                el.dispatchEvent(new InputEvent('input', { bubbles: true, cancelable: true, data: text, inputType: 'insertText' }));
                el.dispatchEvent(new Event('change', { bubbles: true }));

                // Also notify Vue 3 ElInput modelValue directly if present (prevents nextTick revert on SeaArt)
                tryVue3ModelUpdate(el, text);

                return readEditableValue(el) === text.trim();
            }

            if (el.isContentEditable) {
                const selectAll = () => {
                    const selection = window.getSelection();
                    const range = document.createRange();
                    range.selectNodeContents(el);
                    selection.removeAllRanges();
                    selection.addRange(range);
                };

                // 1. Try execCommand select + delete + insertText
                selectAll();
                try {
                    document.execCommand('delete', false);
                    document.execCommand('insertText', false, text);
                } catch (_) {
                    // fallback below
                }

                // 2. If existing default text wasn't replaced (e.g. unfocused window or ProseMirror/TipTap/Lexical),
                // try synthetic Paste event
                if (readEditableValue(el) !== text.trim()) {
                    try {
                        selectAll();
                        const dt = new DataTransfer();
                        dt.setData('text/plain', text);
                        const pasteEvt = new ClipboardEvent('paste', {
                            bubbles: true,
                            cancelable: true,
                            clipboardData: dt,
                        });
                        el.dispatchEvent(pasteEvt);
                    } catch (_) {
                        // fallback below
                    }
                }

                // 3. Final direct DOM replacement fallback (handles ProseMirror/TipTap <p> child & plain contenteditable)
                if (readEditableValue(el) !== text.trim()) {
                    const pChild = el.querySelector('p');
                    if (pChild && el.children.length === 1) {
                        pChild.textContent = text;
                    } else {
                        el.textContent = text;
                    }
                    el.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, data: text, inputType: 'insertReplacementText' }));
                    el.dispatchEvent(new InputEvent('input', { bubbles: true, cancelable: true, data: text, inputType: 'insertReplacementText' }));
                    el.dispatchEvent(new Event('input', { bubbles: true }));
                    el.dispatchEvent(new Event('change', { bubbles: true }));
                    el.dispatchEvent(new Event('blur', { bubbles: true }));
                } else {
                    el.dispatchEvent(new Event('input', { bubbles: true }));
                    el.dispatchEvent(new Event('change', { bubbles: true }));
                }
                return readEditableValue(el) === text.trim();
            }
        } catch (err) {
            console.error('[KENZEN Bridge] Injection error:', err);
        }
        return false;
    }

    function watchForSeaArtSwapAndInject(positiveText, seq, negWasApplied) {
        if (pendingSwapCancel) {
            try { pendingSwapCancel(); } catch (_) {}
            pendingSwapCancel = null;
        }
        const targetTrim = positiveText.trim();
        if (!targetTrim) return;

        let done = false;
        let injectedOnce = false;

        async function tryInjectIfReady() {
            if (done) return;
            const swapped = queryAllDeep('#easyGenerateInput').find(isVisible);
            if (!swapped) return;
            if (injectedOnce && readEditableValue(swapped) === targetTrim) {
                cancel();
                return;
            }
            // Wait a tiny tick for SeaArt's mount/clear to finish
            await sleep(80);
            if (done) return;
            const live = queryAllDeep('#easyGenerateInput').find(isVisible) || swapped;
            if (readEditableValue(live) !== targetTrim) {
                setEditableValue(live, positiveText, false);
                injectedOnce = true;
                await sleep(150);
                if (!done && readEditableValue(live) !== targetTrim) {
                    setEditableValue(live, positiveText, false);
                }
                if (readEditableValue(live) === targetTrim) {
                    const detail = negWasApplied ? 'Positive + Negative' : 'Positive';
                    showToast(`✅ KENZEN → SeaArt: ${detail}`, '#059669');
                    lastApplyTrace += ` | swapHook=ok(len=${readEditableValue(live).length})`;
                    try {
                        await httpRequest('POST', `${BRIDGE_BASE}/ack`, {
                            seq: seq || 0,
                            site: 'SeaArt',
                            url: location.href,
                            pos_applied: true,
                            neg_applied: Boolean(negWasApplied),
                            neg_missing: false,
                            aborted: false,
                            reason: '',
                        });
                    } catch (_) {}
                    cancel();
                }
            }
        }

        const observer = new MutationObserver(() => {
            tryInjectIfReady();
        });
        observer.observe(document.body, { childList: true, subtree: true, attributes: true, attributeFilter: ['id', 'class', 'style'] });

        const onWinFocus = () => {
            setTimeout(tryInjectIfReady, 80);
            setTimeout(tryInjectIfReady, 250);
        };
        const onUserKey = (e) => {
            if (e && e.isTrusted) cancel();
        };
        window.addEventListener('focus', onWinFocus, true);
        document.addEventListener('keydown', onUserKey, true);

        const expireTimer = setTimeout(cancel, 30000);

        function cancel() {
            if (done) return;
            done = true;
            try { observer.disconnect(); } catch (_) {}
            window.removeEventListener('focus', onWinFocus, true);
            document.removeEventListener('keydown', onUserKey, true);
            clearTimeout(expireTimer);
            if (pendingSwapCancel === cancel) pendingSwapCancel = null;
        }

        pendingSwapCancel = cancel;
        // Check immediately too
        tryInjectIfReady();
    }

    function startSeaArtPositiveGuard(positiveText, preTransferText) {
        if (activeGuardCancel) {
            try { activeGuardCancel(); } catch (_) {}
            activeGuardCancel = null;
        }
        const targetTrim = positiveText.trim();
        if (!targetTrim) return;

        let cancelled = false;
        let ticks = 0;
        const maxTicks = 18; // ~2.2s (18 * 120ms)

        const onUserKey = (e) => {
            if (e && e.isTrusted) cancel();
        };
        document.addEventListener('keydown', onUserKey, true);

        const timer = setInterval(() => {
            if (cancelled) return;
            ticks += 1;
            const live = resolveTargetFields();
            const el = live.pos;
            if (el) {
                const cur = readEditableValue(el);
                // Re-inject immediately if SeaArt's delayed placeholder clear wiped it to ""
                // or swapped to a fresh #easyGenerateInput or reverted to the old default text.
                if (cur !== targetTrim && (cur === '' || cur === preTransferText)) {
                    setEditableValue(el, positiveText, false);
                }
            }
            if (ticks >= maxTicks) {
                cancel();
            }
        }, 120);

        function cancel() {
            if (cancelled) return;
            cancelled = true;
            clearInterval(timer);
            document.removeEventListener('keydown', onUserKey, true);
            if (activeGuardCancel === cancel) activeGuardCancel = null;
        }

        activeGuardCancel = cancel;
    }

    async function applyPayload(data, isManual = false) {
        const myGen = ++applyGeneration;
        if (activeGuardCancel) {
            try { activeGuardCancel(); } catch (_) {}
            activeGuardCancel = null;
        }
        if (pendingSwapCancel) {
            try { pendingSwapCancel(); } catch (_) {}
            pendingSwapCancel = null;
        }

        const positive = typeof data.positive === 'string' ? data.positive : '';
        const negative = typeof data.negative === 'string' ? data.negative : '';

        if (!positive.trim() && !negative.trim()) {
            if (isManual) showToast('KENZEN: 送信済みのプロンプトがありません / No prompt sent yet.', '#D97706');
            return false;
        }

        const site = detectSite();

        // SeaArt non-generation page guard (prevents injecting into comment/search boxes on Home or Model pages)
        if (site === 'SeaArt' && !isSeaArtGenerationPage()) {
            showToast(
                '⚠️ KENZEN → SeaArt: Not on image creation page (Transfer aborted).\n画像生成画面（/create/image 等）を開いてから再実行してください。',
                '#D97706',
                6000
            );
            try {
                await httpRequest('POST', `${BRIDGE_BASE}/ack`, {
                    seq: data.seq || 0,
                    site,
                    url: location.href,
                    pos_applied: false,
                    neg_applied: false,
                    neg_missing: false,
                    aborted: true,
                    reason: 'not_create_page',
                });
            } catch (_) {}
            return false;
        }

        const { pos, neg, inactiveTab } = resolveTargetFields();
        const posWanted = Boolean(positive.trim());
        const negWanted = Boolean(negative.trim());

        // SD WebUI safety guard: abort cleanly when user is on Extras / PNG Info / Settings / etc.
        // instead of silently overwriting hidden txt2img prompts in the background.
        if (site === 'SD WebUI' && inactiveTab) {
            showToast(
                '⚠️ KENZEN → SD WebUI: Switch to txt2img or img2img tab (Transfer aborted).\ntxt2img または img2img タブを開いてから再実行してください。',
                '#D97706',
                6000
            );
            try {
                await httpRequest('POST', `${BRIDGE_BASE}/ack`, {
                    seq: data.seq || 0,
                    site,
                    url: location.href,
                    pos_applied: false,
                    neg_applied: false,
                    neg_missing: false,
                    aborted: true,
                    reason: 'inactive_tab',
                });
            } catch (_) {
                // ACK is best-effort
            }
            return false;
        }

        // SeaArt safety guard: if a Negative prompt is included but SeaArt's Negative Prompt
        // box is closed inside "高級設定 / Advanced Settings", abort cleanly with warning only
        // (do NOT inject partial Positive prompt).
        if (site === 'SeaArt' && negWanted && !neg) {
            showToast(
                '⚠️ KENZEN → SeaArt: Negative box is closed (Transfer aborted).\nOpen "Advanced Settings / 高級設定" for Negative Prompt and retry.',
                '#D97706',
                6000
            );
            try {
                await httpRequest('POST', `${BRIDGE_BASE}/ack`, {
                    seq: data.seq || 0,
                    site,
                    url: location.href,
                    pos_applied: false,
                    neg_applied: false,
                    neg_missing: true,
                    aborted: true,
                    reason: 'seaart_neg_closed',
                });
            } catch (_) {
                // ACK is best-effort
            }
            return false;
        }

        let posApplied = false;
        let negApplied = false;

        // Write Negative FIRST so Positive keeps focus at the end (prevents SeaArt blur handlers
        // from reverting placeholder-mode Positive inputs back to default suggestion text).
        if (negWanted && neg && neg !== pos) {
            dispatchActivationClicks(neg);
            await sleep(40);
            if (myGen !== applyGeneration) return false;
            negApplied = setEditableValue(neg, negative, false);
            await sleep(60);
            if (myGen !== applyGeneration) return false;
            if (readEditableValue(neg) !== negative.trim()) {
                negApplied = setEditableValue(neg, negative, true);
            }
        }

        if (posWanted && pos) {
            let activePos = pos;
            const preTransferText = readEditableValue(activePos);

            if (site === 'SeaArt') {
                // On SeaArt, clicking the placeholder-mode textarea (e.g. id="el-id-...") triggers Vue
                // to swap it into #easyGenerateInput and clear the default suggestion asynchronously.
                const wasPlaceholderSwap = activePos.id !== 'easyGenerateInput';
                dispatchActivationClicks(activePos);

                if (wasPlaceholderSwap) {
                    // Wait up to 600ms for #easyGenerateInput to mount, then let its mount/clear tick settle
                    for (let t = 0; t < 12; t++) {
                        await sleep(50);
                        if (myGen !== applyGeneration) return false;
                        const swapped = queryAllDeep('#easyGenerateInput').find(isVisible);
                        if (swapped) {
                            activePos = swapped;
                            await sleep(120);
                            if (myGen !== applyGeneration) return false;
                            break;
                        }
                    }
                } else {
                    await sleep(60);
                    if (myGen !== applyGeneration) return false;
                }

                const liveFields = resolveTargetFields();
                activePos = liveFields.pos || activePos;
            } else {
                dispatchActivationClicks(activePos);
                await sleep(40);
                if (myGen !== applyGeneration) return false;
            }

            posApplied = setEditableValue(activePos, positive, false);
            const after0 = readEditableValue(activePos).length;
            const rawPos = activePos.wrappedJSObject || activePos;
            const hasVue = Boolean(rawPos.__vueParentComponent);
            const veiKeys = rawPos._vei ? Object.keys(rawPos._vei).join(',') : 'none';

            // Wait briefly and check if SeaArt swapped or cleared right after writing
            const checkLog = [];
            for (const waitMs of [150, 300]) {
                await sleep(waitMs);
                if (myGen !== applyGeneration) return false;
                const checkFields = resolveTargetFields();
                activePos = checkFields.pos || activePos;
                const curLen = readEditableValue(activePos).length;
                checkLog.push(`+${waitMs}ms(id=${activePos.id},len=${curLen})`);
                if (readEditableValue(activePos) !== positive.trim()) {
                    posApplied = setEditableValue(activePos, positive, false);
                }
            }
            if (myGen !== applyGeneration) return false;
            posApplied = readEditableValue(activePos) === positive.trim();
            lastApplyTrace = `seq=${data.seq} wantPosLen=${positive.trim().length} initId=${pos.id} preLen=${preTransferText.length} finalId=${activePos.id} after0=${after0} ${checkLog.join(' ')} finalLen=${readEditableValue(activePos).length} hasVue=${hasVue} vei=[${veiKeys}]`;

            // Keep guarding for ~2.2s on SeaArt in case the delayed placeholder clear fires a beat later;
            // and if SeaArt still hasn't swapped from dummy el-id-... to #easyGenerateInput yet,
            // attach a swap watcher so the moment #easyGenerateInput mounts (e.g. when returning to browser),
            // Positive is injected automatically.
            if (site === 'SeaArt') {
                if (activePos.id !== 'easyGenerateInput' || !posApplied) {
                    watchForSeaArtSwapAndInject(positive, data.seq || 0, negApplied);
                } else {
                    startSeaArtPositiveGuard(positive, preTransferText);
                }
            }
        }

        const posMissing = posWanted && !posApplied;
        const negMissing = negWanted && !negApplied;

        if (posApplied || negApplied) {
            if (posMissing) {
                showToast(
                    `⚠️ KENZEN → ${site}: ネガティブのみ反映（ポジティブ欄が見つからないか上書きできませんでした）\n右下の「KENZEN」→「🎯 ポジ欄を指定」で指定してください。`,
                    '#D97706',
                    6000
                );
            } else if (negMissing) {
                showToast(
                    `⚠️ KENZEN → ${site}: ポジティブのみ反映\nネガティブ欄が見つかりませんでした（Negative box not found）`,
                    '#D97706',
                    5500
                );
            } else {
                const detail =
                    posApplied && negApplied
                        ? 'Positive + Negative'
                        : posApplied
                        ? 'Positive'
                        : 'Negative';
                showToast(`✅ KENZEN → ${site}: ${detail}`, '#059669');
            }
            try {
                await httpRequest('POST', `${BRIDGE_BASE}/ack`, {
                    seq: data.seq || 0,
                    site,
                    url: location.href,
                    pos_applied: posApplied,
                    neg_applied: negApplied,
                    neg_missing: negMissing,
                    aborted: false,
                });
            } catch (_) {
                // ACK is best-effort
            }
            return true;
        } else {
            showToast(
                '⚠️ KENZEN: 入力欄が見つかりません。右下の「KENZEN」から欄を指定できます。\nInput box not found. Click "KENZEN" badge to bind fields.',
                '#DC2626',
                5500
            );
            return false;
        }
    }

    // ==================== Floating Status Pill & Toast UI ====================

    let pillEl = null;
    let menuEl = null;
    let debugBtnEl = null;
    let toastEl = null;
    let toastTimer = null;

    function showToast(msg, bgColor = '#1E293B', duration = 3000) {
        ensureUI();
        toastEl.textContent = msg;
        toastEl.style.background = bgColor;
        toastEl.style.opacity = '1';
        toastEl.style.transform = 'translateY(0)';
        if (toastTimer) clearTimeout(toastTimer);
        toastTimer = setTimeout(() => {
            if (toastEl) {
                toastEl.style.opacity = '0';
                toastEl.style.transform = 'translateY(8px)';
            }
        }, duration);
    }

    function updatePillStatus() {
        if (!pillEl) return;
        const dot = isConnected ? '🟢' : '⚪';
        const site = detectSite();
        const debugTag = DEBUG_MODE ? ' [DEBUG]' : '';
        pillEl.textContent = `${dot} KENZEN${debugTag}`;
        pillEl.title = isConnected
            ? `KENZEN SeaArt Helper Connected (${site}) - Click for menu / 接続中（クリックでメニュー）`
            : `KENZEN SeaArt Helper Disconnected (Start app on 127.0.0.1:17865) / 未接続`;
        pillEl.style.borderColor = DEBUG_MODE ? '#3B82F6' : (isConnected ? '#10B981' : '#64748B');
    }

    function startFieldPicker(mode) {
        pickMode = mode;
        menuOpen = false;
        if (menuEl) menuEl.style.display = 'none';
        const label = mode === 'positive' ? 'Positive / ポジティブ' : 'Negative / ネガティブ';
        showToast(`🎯 ${label} の入力欄をクリックしてください / Click the ${label} input box now`, '#2563EB', 6000);
    }

    function onDocumentClickCapture(e) {
        const insideBridge = Boolean(e.target && e.target.closest && e.target.closest('#kenzen-bridge-root'));
        if (!pickMode) {
            // Close floating menu cleanly when clicking anywhere outside the KENZEN pill/menu
            if (menuOpen && !insideBridge && menuEl) {
                menuOpen = false;
                menuEl.style.display = 'none';
            }
            return;
        }
        if (insideBridge) return;

        const target = e.target.closest(EDITABLE_SELECTOR + ', input[type="text"]') || e.target;
        if (target && (target.tagName === 'TEXTAREA' || target.tagName === 'INPUT' || target.isContentEditable)) {
            e.preventDefault();
            e.stopPropagation();
            const cssPath = buildCssPath(target);
            if (pickMode === 'positive') {
                customPosEl = target;
                try { if (cssPath) localStorage.setItem(STORAGE_POS_SEL, cssPath); } catch (_) {}
                showToast('✅ Positive 欄を登録しました（保存済） / Positive field bound!', '#059669');
            } else {
                customNegEl = target;
                try { if (cssPath) localStorage.setItem(STORAGE_NEG_SEL, cssPath); } catch (_) {}
                showToast('✅ Negative 欄を登録しました（保存済） / Negative field bound!', '#059669');
            }
            pickMode = null;
        } else {
            showToast('⚠️ テキスト入力欄をクリックしてください / Please click a text input box.', '#D97706');
            pickMode = null;
        }
    }

    function ensureUI() {
        if (document.getElementById('kenzen-bridge-root')) return;
        if (!document.body) return;

        const root = document.createElement('div');
        root.id = 'kenzen-bridge-root';
        root.style.cssText = [
            'position: fixed',
            'right: 16px',
            'bottom: 16px',
            'z-index: 2147483646',
            'font-family: "Segoe UI", "Meiryo", sans-serif',
            'display: flex',
            'flex-direction: column',
            'align-items: flex-end',
            'gap: 6px',
            'pointer-events: none',
        ].join(';');

        toastEl = document.createElement('div');
        toastEl.style.cssText = [
            'pointer-events: none',
            'color: #FFFFFF',
            'background: #1E293B',
            'padding: 8px 12px',
            'border-radius: 8px',
            'font-size: 12px',
            'font-weight: 600',
            'white-space: pre-line',
            'box-shadow: 0 4px 14px rgba(0,0,0,0.3)',
            'opacity: 0',
            'transform: translateY(8px)',
            'transition: opacity 0.2s ease, transform 0.2s ease',
            'max-width: 340px',
        ].join(';');

        menuEl = document.createElement('div');
        menuEl.style.cssText = [
            'pointer-events: auto',
            'display: none',
            'flex-direction: column',
            'gap: 4px',
            'background: #0F172A',
            'color: #F8FAFC',
            'border: 1px solid #334155',
            'border-radius: 8px',
            'padding: 8px',
            'box-shadow: 0 6px 20px rgba(0,0,0,0.35)',
            'min-width: 215px',
            'font-size: 12px',
        ].join(';');

        function makeMenuBtn(text, onClick) {
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.textContent = text;
            btn.style.cssText = [
                'background: #1E293B',
                'color: #F8FAFC',
                'border: 1px solid #334155',
                'border-radius: 6px',
                'padding: 6px 10px',
                'text-align: left',
                'cursor: pointer',
                'font-size: 12px',
            ].join(';');
            btn.onmouseenter = () => (btn.style.background = '#334155');
            btn.onmouseleave = () => (btn.style.background = '#1E293B');
            btn.onclick = onClick;
            return btn;
        }

        menuEl.appendChild(
            makeMenuBtn('📥 Pull Latest / 最新を受信', async () => {
                pickMode = null;
                menuOpen = false;
                menuEl.style.display = 'none';
                try {
                    let data;
                    try {
                        data = await httpRequest('GET', `${BRIDGE_BASE}/pull?site=${getSiteKey()}`);
                    } catch (_) {
                        // Fallback for older servers without /pull
                        data = await httpRequest('GET', `${BRIDGE_BASE}/latest?visible=1&site=${getSiteKey()}`);
                    }
                    isConnected = true;
                    updatePillStatus();
                    if (typeof data.session_id === 'string') lastSessionId = data.session_id;
                    if (typeof data.seq === 'number') lastSeq = data.seq;
                    await applyPayload(data, true);
                } catch (_) {
                    isConnected = false;
                    updatePillStatus();
                    showToast('⚠️ KENZEN SeaArt Helper が起動していません / App not running.', '#DC2626');
                }
            })
        );
        menuEl.appendChild(makeMenuBtn('🎯 Bind Positive / ポジ欄を指定', () => startFieldPicker('positive')));
        menuEl.appendChild(makeMenuBtn('🎯 Bind Negative / ネガ欄を指定', () => startFieldPicker('negative')));
        menuEl.appendChild(
            makeMenuBtn('🔄 Reset Bindings / 指定解除', () => {
                pickMode = null;
                customPosEl = null;
                customNegEl = null;
                try {
                    localStorage.removeItem(STORAGE_POS_SEL);
                    localStorage.removeItem(STORAGE_NEG_SEL);
                } catch (_) {}
                menuOpen = false;
                menuEl.style.display = 'none';
                showToast('🔄 自動検出モードに戻しました / Reset to auto-detect.', '#475569');
            })
        );
        debugBtnEl = makeMenuBtn('🔍 Copy DOM Info / 診断コピー', async () => {
            menuOpen = false;
            menuEl.style.display = 'none';
            const report = buildDiagnosticReport();
            console.info(report);
            try {
                await navigator.clipboard.writeText(report);
                showToast('📋 診断情報をクリップボードにコピーしました / Diagnostic copied!', '#2563EB', 4000);
            } catch (_) {
                showToast('🔍 診断情報をコンソール（F12）に出力しました', '#2563EB', 4000);
            }
        });
        debugBtnEl.style.display = DEBUG_MODE ? 'block' : 'none';
        menuEl.appendChild(debugBtnEl);

        pillEl = document.createElement('button');
        pillEl.type = 'button';
        pillEl.style.cssText = [
            'pointer-events: auto',
            'background: rgba(15, 23, 42, 0.88)',
            'color: #F8FAFC',
            'border: 1.5px solid #64748B',
            'border-radius: 999px',
            'padding: 5px 12px',
            'font-size: 12px',
            'font-weight: 700',
            'cursor: pointer',
            'box-shadow: 0 2px 10px rgba(0,0,0,0.28)',
        ].join(';');
        pillEl.onclick = (e) => {
            const showDebug = DEBUG_MODE || Boolean(e && e.shiftKey);
            if (e && e.shiftKey) {
                menuOpen = true;
            } else {
                menuOpen = !menuOpen;
            }
            if (debugBtnEl) {
                debugBtnEl.style.display = showDebug ? 'block' : 'none';
            }
            menuEl.style.display = menuOpen ? 'flex' : 'none';
        };

        root.appendChild(toastEl);
        root.appendChild(menuEl);
        root.appendChild(pillEl);
        document.body.appendChild(root);
        updatePillStatus();
    }

    // ==================== Polling Loop ====================

    async function pollOnce() {
        if (isPolling) return;
        isPolling = true;
        pollTimer = null;
        ensureUI();
        const visFlag = document.hidden ? 0 : 1;
        const siteKey = getSiteKey();
        try {
            const data = await httpRequest('GET', `${BRIDGE_BASE}/latest?visible=${visFlag}&site=${siteKey}`);
            if (!isConnected) {
                isConnected = true;
                updatePillStatus();
            }
            const seq = typeof data.seq === 'number' ? data.seq : 0;
            const sess = typeof data.session_id === 'string' ? data.session_id : null;
            const target = typeof data.target === 'string' ? data.target.toLowerCase() : 'auto';

            // Detect KENZEN desktop app restart (new session_id -> reset lastSeq to 0 so 1st transfer works!)
            if (sess && lastSessionId !== null && sess !== lastSessionId) {
                lastSessionId = sess;
                lastSeq = 0;
            } else if (sess && lastSessionId === null) {
                lastSessionId = sess;
            }

            if (lastSeq === null) {
                // First poll after page load: sync seq without overwriting existing user inputs
                lastSeq = seq;
            } else if (seq > lastSeq) {
                lastSeq = seq;
                // Respect target routing ('auto', 'sd-webui', 'seaart') and active visibility
                const targetMatches = target === 'auto' || target === siteKey;
                if (!document.hidden && targetMatches) {
                    await applyPayload(data, false);
                }
            }
        } catch (_) {
            if (isConnected) {
                isConnected = false;
                updatePillStatus();
            }
        } finally {
            isPolling = false;
            const delay = !isConnected
                ? POLL_DISCONNECTED_MS
                : (document.hidden ? POLL_HIDDEN_MS : POLL_CONNECTED_MS);
            if (pollTimer) clearTimeout(pollTimer);
            pollTimer = setTimeout(pollOnce, delay);
        }
    }

    document.addEventListener('visibilitychange', () => {
        if (!document.hidden && !isPolling) {
            if (pollTimer) clearTimeout(pollTimer);
            pollTimer = setTimeout(pollOnce, 100);
        }
    });

    document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') {
            if (pickMode) {
                pickMode = null;
                showToast('キャンセルしました / Field binding cancelled.', '#475569', 2000);
            }
            if (menuOpen && menuEl) {
                menuOpen = false;
                menuEl.style.display = 'none';
            }
        }
    });

    document.addEventListener('click', onDocumentClickCapture, true);

    // Wait briefly for SPA mount, then start
    setTimeout(() => {
        ensureUI();
        pollOnce();
    }, 600);
})();
