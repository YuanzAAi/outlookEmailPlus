        // ==================== 临时邮箱相关 ====================

        let tempEmailOptionsCache = new Map();
        let tempEmailOptionsState = new Map();
        let tempEmailOptionsRequestSeq = 0;
        let tempEmailSearchQuery = '';
        let tempEmailDomainFilter = '';

        // BUG-05: 快速切换临时邮箱/从普通邮箱切换到临时邮箱时，旧请求与轮询可能污染当前 UI。
        // - tempEmailMessagesRequestSeq / tempEmailDetailRequestSeq 用于丢弃过期请求的响应（stale guard）。
        // - selectTempEmail 主动 stopAllPolls，避免轮询继续跑 /api/emails 导致报错与串号。
        let tempEmailMessagesRequestSeq = 0;
        let tempEmailDetailRequestSeq = 0;
        let tempEmailSentRequestSeq = 0;
        let tempEmailComposeSeq = 0;
        let tempComposeSendingSeq = 0;
        let tempEmailViewMode = 'inbox';
        let tempEmailSentItems = [];
        let tempComposeAttachments = [];
        let tempComposeReplyHeaders = null;
        let tempComposeIsReplyDraft = false;
        const EDU_MAIL_PROVIDER_NAME = 'edumail';
        // 收藏视图是 Provider 下拉中的筛选项，不对应真实 Provider
        const TEMP_EMAIL_STARRED_VIEW = '__starred__';
        const TEMP_COMPOSE_MAX_ATTACHMENTS = 5;
        const TEMP_COMPOSE_MAX_SINGLE_BYTES = 10 * 1024 * 1024;
        const TEMP_COMPOSE_MAX_TOTAL_BYTES = 15 * 1024 * 1024;
        const TEMP_REPLY_RFC_MSG_ID_PATTERN = "<[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+(?:\\.[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+)*@(?:[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+(?:\\.[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+)*|\\[[\\x21-\\x5a\\x5e-\\x7e]+\\])>";
        const TEMP_REPLY_RFC_MSG_ID_RE = new RegExp(`^${TEMP_REPLY_RFC_MSG_ID_PATTERN}$`);
        const TEMP_REPLY_REFERENCES_TOKEN_RE = new RegExp(TEMP_REPLY_RFC_MSG_ID_PATTERN, 'g');
        const TEMP_REPLY_MAX_REFERENCES = 20;
        const TEMP_REPLY_MAX_HEADER_LEN = 980;
        const TEMP_REPLY_MAX_QUOTE_CHARS = 8000;
        const TEMP_COMPOSE_BLOCKED_EXTENSIONS = new Set([
            '.ade', '.adp', '.app', '.asp',
            '.bas', '.bat',
            '.cer', '.chm', '.cmd', '.com', '.cpl', '.crt', '.csh',
            '.der', '.dll',
            '.exe',
            '.fxp',
            '.gadget',
            '.hlp', '.hta',
            '.inf', '.ins', '.isp', '.its',
            '.js', '.jse',
            '.ksh',
            '.lib', '.lnk',
            '.mad', '.maf', '.mag', '.mam', '.maq', '.mar', '.mas', '.mat', '.mau', '.mav', '.maw',
            '.mda', '.mdb', '.mde', '.mdt', '.mdw', '.mdz',
            '.msc', '.msh', '.msh1', '.msh2', '.mshxml', '.msh1xml', '.msh2xml', '.msi', '.msp', '.mst',
            '.ops',
            '.pcd', '.pif', '.plg', '.prf', '.prg', '.ps1', '.ps1xml', '.ps2', '.ps2xml', '.psc1', '.psc2',
            '.reg',
            '.scf', '.scr', '.sct', '.sh', '.shb', '.shs', '.sys',
            '.tmp',
            '.url',
            '.vb', '.vbe', '.vbs', '.vps', '.vsmacros', '.vss', '.vst', '.vsw', '.vxd',
            '.ws', '.wsc', '.wsf', '.wsh',
            '.xnk'
        ]);

        function formatTempAttachmentSize(bytes) {
            const value = Number(bytes) || 0;
            if (value < 1024) return `${value} B`;
            if (value < 1024 * 1024) return `${(value / 1024).toFixed(1)} KB`;
            return `${(value / (1024 * 1024)).toFixed(2)} MB`;
        }

        function getTempAttachmentExtension(filename) {
            const cleaned = String(filename || '').trim().replace(/[. ]+$/, '');
            const dotIndex = cleaned.lastIndexOf('.');
            if (dotIndex < 0 || dotIndex >= cleaned.length - 1) return '';
            return cleaned.slice(dotIndex).toLowerCase();
        }

        function hasTempAttachmentControlChars(value) {
            for (let i = 0; i < value.length; i++) {
                const code = value.charCodeAt(i);
                if (code <= 0x1f || code === 0x7f) return true;
            }
            return false;
        }

        function isTempAttachmentFilenameValid(filename) {
            const name = String(filename || '').trim();
            if (!name || name.length > 255) return false;
            if (name === '.' || name.includes('..') || name.includes('/') || name.includes('\\')) return false;
            return !hasTempAttachmentControlChars(name);
        }

        function readFileAsPureBase64(file) {
            return new Promise((resolve, reject) => {
                const reader = new FileReader();
                reader.onload = () => {
                    const result = typeof reader.result === 'string' ? reader.result : '';
                    const commaIndex = result.indexOf(',');
                    if (commaIndex < 0) {
                        reject(new Error('附件编码失败'));
                        return;
                    }
                    resolve(result.slice(commaIndex + 1));
                };
                reader.onerror = () => reject(new Error('读取附件失败'));
                reader.readAsDataURL(file);
            });
        }

        function escapeTempHtmlAttr(value) {
            return String(value ?? '')
                .replace(/&/g, '&amp;')
                .replace(/"/g, '&quot;')
                .replace(/'/g, '&#39;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;');
        }

        function isTempComposeSending() {
            return tempComposeSendingSeq !== 0 && tempComposeSendingSeq === tempEmailComposeSeq;
        }

        function updateTempComposeAttachmentTrigger() {
            const triggerBtn = document.getElementById('tempComposeAttachBtn');
            if (!triggerBtn) return;
            const sending = isTempComposeSending();
            const reachedMax = tempComposeAttachments.length >= TEMP_COMPOSE_MAX_ATTACHMENTS;
            triggerBtn.disabled = sending || reachedMax;
            triggerBtn.textContent = reachedMax
                ? `📎 ${translateAppTextLocal('已达上限')} (${TEMP_COMPOSE_MAX_ATTACHMENTS}/${TEMP_COMPOSE_MAX_ATTACHMENTS})`
                : `📎 ${translateAppTextLocal('添加附件')}`;
        }

        function triggerTempComposeAttachmentPicker() {
            if (isTempComposeSending()) return;
            if (tempComposeAttachments.length >= TEMP_COMPOSE_MAX_ATTACHMENTS) {
                showToast(translateAppTextLocal('最多只能添加 5 个附件'), 'warning');
                return;
            }
            const input = document.getElementById('tempComposeAttachments');
            if (input && !input.disabled && typeof input.click === 'function') {
                input.click();
            }
        }

        function renderTempComposeAttachmentList() {
            updateTempComposeAttachmentTrigger();
            const listEl = document.getElementById('tempComposeAttachmentList');
            if (!listEl) return;
            if (!tempComposeAttachments.length) {
                listEl.innerHTML = '';
                if (listEl.style) listEl.style.display = 'none';
                return;
            }
            if (listEl.style) listEl.style.display = '';
            const sending = isTempComposeSending();
            const removeLabel = escapeTempHtmlAttr(translateAppTextLocal('移除附件'));
            const totalSize = tempComposeAttachments.reduce((sum, file) => sum + (Number(file.size) || 0), 0);
            listEl.innerHTML = `
                <div class="temp-mail-attachment-items">
                    ${tempComposeAttachments.map((file, index) => `
                        <span class="temp-mail-attachment-chip">
                            <span class="temp-mail-attachment-name" title="${escapeTempHtmlAttr(file.name)}">📎 ${escapeHtml(file.name)}</span>
                            <span class="temp-mail-attachment-size">${escapeHtml(formatTempAttachmentSize(file.size))}</span>
                            <button type="button" class="temp-mail-attachment-remove" onclick="removeTempComposeAttachment(${index})" title="${removeLabel}" aria-label="${removeLabel}"${sending ? ' disabled' : ''}>×</button>
                        </span>
                    `).join('')}
                </div>
                <div class="temp-mail-attachment-summary">${translateAppTextLocal('已选')} ${tempComposeAttachments.length}/${TEMP_COMPOSE_MAX_ATTACHMENTS} · ${escapeHtml(formatTempAttachmentSize(totalSize))} / 15 MB</div>
            `;
        }

        function stripTempRfcComments(raw) {
            let out = '';
            let inQuotes = false;
            let commentDepth = 0;
            let escaped = false;
            for (let i = 0; i < raw.length; i++) {
                const ch = raw[i];
                if (escaped) {
                    if (commentDepth === 0) out += ch;
                    escaped = false;
                    continue;
                }
                if (ch === '\\' && (inQuotes || commentDepth > 0)) {
                    if (commentDepth === 0) out += ch;
                    escaped = true;
                    continue;
                }
                if (commentDepth === 0 && ch === '"') {
                    inQuotes = !inQuotes;
                    out += ch;
                    continue;
                }
                if (!inQuotes && ch === '(') {
                    commentDepth += 1;
                    if (commentDepth === 1) out += ' ';
                    continue;
                }
                if (!inQuotes && ch === ')') {
                    if (commentDepth === 0) return null;
                    commentDepth -= 1;
                    continue;
                }
                if (commentDepth === 0) {
                    out += ch;
                }
            }
            if (escaped || inQuotes || commentDepth !== 0) {
                return null;
            }
            return out.trim();
        }

        function parseTempReplyRecipient(detail) {
            // 优先使用后端经 RFC 5322 解析后下发的明确地址，避免前端对含注释或编码显示名的头信息误判
            const explicitEmail = String(detail?.reply_to_email || '').trim();
            if (explicitEmail && explicitEmail.includes('@') && !/\s/.test(explicitEmail)) {
                return {
                    email: explicitEmail,
                    name: String(detail?.reply_to_name || '').trim()
                };
            }
            const candidates = [
                String(detail?.reply_to || '').trim(),
                String(detail?.from || '').trim()
            ];
            for (const raw of candidates) {
                if (!raw) continue;
                // 支持嵌套括号、引号与反斜杠转义；语法不闭合时 fail-closed 跳过，避免误选伪造地址
                const withoutComments = stripTempRfcComments(raw);
                if (!withoutComments) continue;
                const angleMatches = Array.from(withoutComments.matchAll(/<([^<>\s]+@[^<>\s]+)>/g));
                if (angleMatches.length > 0) {
                    const lastMatch = angleMatches[angleMatches.length - 1];
                    const email = lastMatch[1].trim();
                    const rawName = withoutComments.slice(0, lastMatch.index).trim().replace(/^["']|["']$/g, '').trim();
                    return { email, name: rawName };
                }
                if (/^[^\s<>,"'()]+@[^\s<>,"'()]+$/.test(withoutComments)) {
                    return { email: withoutComments, name: '' };
                }
            }
            return { email: '', name: '' };
        }

        function formatTempReplySubject(subject) {
            const cleaned = String(subject || '').trim();
            if (!cleaned || cleaned === '无主题') return 'Re: ';
            if (/^re:\s*/i.test(cleaned)) return cleaned;
            return `Re: ${cleaned}`;
        }

        function extractTempPlainTextForReply(detail) {
            const plain = String(detail?.text_content || '').trim();
            if (plain) {
                return plain.slice(0, TEMP_REPLY_MAX_QUOTE_CHARS);
            }
            const rawBody = String(detail?.body || '').trim();
            if (!rawBody) return '';
            if (detail?.body_type !== 'html') {
                return rawBody.slice(0, TEMP_REPLY_MAX_QUOTE_CHARS);
            }
            const stripped = rawBody
                .replace(/<style[\s\S]*?<\/style>/gi, ' ')
                .replace(/<script[\s\S]*?<\/script>/gi, ' ')
                .replace(/<br\s*\/?>/gi, '\n')
                .replace(/<\/(p|div|li|tr|h[1-6]|blockquote)>/gi, '\n')
                .replace(/<[^>]+>/g, '')
                .replace(/&nbsp;/gi, ' ')
                .replace(/&amp;/gi, '&')
                .replace(/&lt;/gi, '<')
                .replace(/&gt;/gi, '>')
                .replace(/&quot;/gi, '"')
                .replace(/&#39;/gi, "'")
                .replace(/\r\n?/g, '\n')
                .replace(/\n{3,}/g, '\n\n')
                .trim();
            return stripped.slice(0, TEMP_REPLY_MAX_QUOTE_CHARS);
        }

        function buildTempReplyQuote(detail) {
            const fromText = String(detail?.from || '').trim();
            const dateText = String(detail?.date || '').trim();
            const subjectText = String(detail?.subject || '').trim();
            const bodyText = extractTempPlainTextForReply(detail);
            const metaLines = [];
            if (fromText) metaLines.push(`${translateAppTextLocal('发件人')}: ${fromText}`);
            if (dateText) metaLines.push(`${translateAppTextLocal('时间')}: ${dateText}`);
            if (subjectText) metaLines.push(`${translateAppTextLocal('主题')}: ${subjectText}`);
            const quotedBody = bodyText
                ? bodyText.split('\n').map(line => (line ? `> ${line}` : '>')).join('\n')
                : '';
            const sections = [
                '',
                '',
                `-------- ${translateAppTextLocal('原始邮件')} --------`,
                metaLines.join('\n')
            ];
            if (quotedBody) {
                sections.push('', quotedBody);
            }
            return sections.join('\n');
        }

        function buildTempReplyHeaders(detail) {
            const rawMsgId = String(detail?.rfc_message_id || '').trim();
            const inReplyTo = rawMsgId.length <= TEMP_REPLY_MAX_HEADER_LEN && TEMP_REPLY_RFC_MSG_ID_RE.test(rawMsgId)
                ? rawMsgId
                : '';
            const refTokens = [];
            const seen = new Set();
            const rawRefs = String(detail?.references || '').trim();
            if (rawRefs) {
                // 兼容 RFC 5322 相邻无空格 msg-id（<a@x.com><b@x.com>）
                TEMP_REPLY_REFERENCES_TOKEN_RE.lastIndex = 0;
                let match = null;
                while ((match = TEMP_REPLY_REFERENCES_TOKEN_RE.exec(rawRefs)) !== null) {
                    const token = match[0];
                    if (token.length > TEMP_REPLY_MAX_HEADER_LEN || !TEMP_REPLY_RFC_MSG_ID_RE.test(token) || seen.has(token)) {
                        continue;
                    }
                    seen.add(token);
                    refTokens.push(token);
                }
            }
            if (inReplyTo && !seen.has(inReplyTo)) {
                refTokens.push(inReplyTo);
            }
            let cappedRefs = refTokens;
            if (refTokens.length > TEMP_REPLY_MAX_REFERENCES) {
                // 保留根消息 ID 与最新的 19 条会话节点，确保长会话不断链
                cappedRefs = [refTokens[0], ...refTokens.slice(-(TEMP_REPLY_MAX_REFERENCES - 1))];
            }
            // 同时满足 RFC 5322 单行头总长 <= 980 字节：优先保留根消息与最新节点
            while (cappedRefs.length > 1 && cappedRefs.join(' ').length > TEMP_REPLY_MAX_HEADER_LEN) {
                if (cappedRefs.length > 2) {
                    cappedRefs.splice(1, 1);
                } else {
                    cappedRefs.shift();
                }
            }
            const references = cappedRefs.join(' ');
            if (!inReplyTo && !references) return null;
            return {
                in_reply_to: inReplyTo,
                references
            };
        }

        function handleTempComposeAttachmentSelect(event) {
            const input = event && event.target ? event.target : null;
            if (isTempComposeSending()) {
                if (input) input.value = '';
                return;
            }
            const pickedFiles = input && input.files ? Array.from(input.files) : [];
            if (!pickedFiles.length) return;

            let totalBytes = tempComposeAttachments.reduce((sum, file) => sum + (Number(file.size) || 0), 0);
            let firstError = '';

            for (const file of pickedFiles) {
                const filename = String(file.name || '').trim();
                if (!isTempAttachmentFilenameValid(filename)) {
                    firstError = firstError || translateAppTextLocal('附件文件名无效或包含非法字符');
                    continue;
                }
                if (!file.size || file.size <= 0) {
                    firstError = firstError || `${filename}: ${translateAppTextLocal('空文件无法作为附件发送')}`;
                    continue;
                }
                const ext = getTempAttachmentExtension(filename);
                if (ext && TEMP_COMPOSE_BLOCKED_EXTENSIONS.has(ext)) {
                    firstError = firstError || `${filename}: ${translateAppTextLocal('不支持发送该类型附件')} (${ext})`;
                    continue;
                }
                if (file.size > TEMP_COMPOSE_MAX_SINGLE_BYTES) {
                    firstError = firstError || `${filename}: ${translateAppTextLocal('单个附件不能超过 10 MB')}`;
                    continue;
                }
                if (tempComposeAttachments.length >= TEMP_COMPOSE_MAX_ATTACHMENTS) {
                    firstError = firstError || translateAppTextLocal('最多只能添加 5 个附件');
                    break;
                }
                if (totalBytes + file.size > TEMP_COMPOSE_MAX_TOTAL_BYTES) {
                    firstError = firstError || translateAppTextLocal('附件总大小不能超过 15 MB');
                    continue;
                }
                tempComposeAttachments.push(file);
                totalBytes += file.size;
            }

            if (input) input.value = '';
            renderTempComposeAttachmentList();
            if (firstError) {
                showToast(firstError, 'warning');
            }
        }

        function removeTempComposeAttachment(index) {
            if (isTempComposeSending()) return;
            if (index < 0 || index >= tempComposeAttachments.length) return;
            tempComposeAttachments.splice(index, 1);
            renderTempComposeAttachmentList();
        }

        function getTempEmailOptionsProviderName(providerName = null) {
            const explicitProvider = String(providerName || '').trim();
            if (explicitProvider) return explicitProvider;
            const providerSelect = document.getElementById('tempEmailProviderSelect');
            return providerSelect && providerSelect.value ? providerSelect.value.trim() : '';
        }

        function getTempEmailOptionsCacheKey(providerName) {
            return getTempEmailOptionsProviderName(providerName) || '__default__';
        }

        function isEduMailProvider(providerName = null) {
            return getTempEmailOptionsProviderName(providerName) === EDU_MAIL_PROVIDER_NAME;
        }

        function isStarredTempEmailView(providerName = null) {
            return getTempEmailOptionsProviderName(providerName) === TEMP_EMAIL_STARRED_VIEW;
        }

        // 教育邮箱与收藏视图均不可创建邮箱，返回 true 表示当前为只读视图
        function configureTempEmailProviderControls(providerName = null) {
            const eduMode = isEduMailProvider(providerName);
            const starredView = isStarredTempEmailView(providerName);
            const readOnlyView = eduMode || starredView;
            const prefixInput = document.getElementById('tempEmailPrefixInput');
            const domainSelect = document.getElementById('tempEmailDomainSelect');
            const hint = document.getElementById('tempEmailOptionsHint');
            const status = document.getElementById('tempEmailOptionsStatus');
            const providerSelect = document.getElementById('tempEmailProviderSelect');
            // 供 CSS 按当前选项绘制 Provider 图标
            if (providerSelect) providerSelect.dataset.provider = providerSelect.value;
            if (prefixInput) prefixInput.disabled = readOnlyView;
            document.querySelectorAll('.temp-email-create-action').forEach(button => {
                button.disabled = readOnlyView;
            });
            // 收藏视图只做筛选，隐藏仅用于创建的前缀/域名/提示行
            [prefixInput, domainSelect, hint].forEach(element => {
                if (element) element.style.display = starredView ? 'none' : '';
            });
            if (starredView && status) {
                status.textContent = '';
                status.style.display = 'none';
            }
            if (eduMode) {
                if (domainSelect) {
                    domainSelect.disabled = true;
                    domainSelect.innerHTML = `<option value="">${translateAppTextLocal('共享转发邮箱')}</option>`;
                }
                if (hint) hint.textContent = translateAppTextLocal('教育邮箱通过已配置的共享转发邮箱只读收信。');
                if (status) {
                    status.textContent = '';
                    status.style.display = 'none';
                }
            }
            return readOnlyView;
        }

        function getTempEmailProviderDisplayLabel(providerName, options) {
            const select = document.getElementById('tempEmailProviderSelect');
            if (select) {
                const matchedOption = Array.from(select.options).find(option => option.value === providerName);
                if (matchedOption && matchedOption.textContent) {
                    return matchedOption.textContent.trim();
                }
            }
            return String((options && (options.provider_label || options.provider_name)) || providerName || translateAppTextLocal('当前 Provider'));
        }

        function supportsManualDomainSelection(options, domains) {
            if (!domains.length) return false;
            const strategy = String((options && options.domain_strategy) || '').trim().toLowerCase();
            if (!strategy) return true;
            return strategy === 'manual' || strategy === 'manual_only' || strategy === 'auto_or_manual';
        }

        async function loadTempEmailOptions(forceRefresh = false, providerName = null) {
            const resolvedProviderName = getTempEmailOptionsProviderName(providerName);
            if (configureTempEmailProviderControls(resolvedProviderName)) {
                return null;
            }
            const cacheKey = getTempEmailOptionsCacheKey(resolvedProviderName);
            const requestSeq = ++tempEmailOptionsRequestSeq;

            if (!forceRefresh && tempEmailOptionsCache.has(cacheKey)) {
                const cachedOptions = tempEmailOptionsCache.get(cacheKey);
                renderTempEmailOptions({ status: 'loaded', options: cachedOptions, providerName: resolvedProviderName });
                return cachedOptions;
            }

            try {
                const url = resolvedProviderName
                    ? `/api/temp-emails/options?provider_name=${encodeURIComponent(resolvedProviderName)}`
                    : '/api/temp-emails/options';
                const response = await fetch(url);
                if (!response.ok) {
                    throw new Error(`HTTP ${response.status}`);
                }
                const data = await response.json();
                if (data.success && data.options) {
                    tempEmailOptionsState.set(cacheKey, 'loaded');
                    tempEmailOptionsCache.set(cacheKey, data.options);
                    if (requestSeq === tempEmailOptionsRequestSeq && getTempEmailOptionsProviderName() === resolvedProviderName) {
                        renderTempEmailOptions({ status: 'loaded', options: data.options, providerName: resolvedProviderName });
                    }
                    return data.options;
                }
                throw new Error(
                    window.resolveApiErrorMessage
                        ? window.resolveApiErrorMessage(data.error || data, '加载失败', 'Load failed')
                        : (data.error && data.error.message ? data.error.message : '加载失败')
                );
            } catch (error) {
                tempEmailOptionsState.set(cacheKey, 'error');
                console.error('加载临时邮箱配置失败:', error);
                if (requestSeq === tempEmailOptionsRequestSeq && getTempEmailOptionsProviderName() === resolvedProviderName) {
                    renderTempEmailOptions({
                        status: 'error',
                        providerName: resolvedProviderName,
                        errorMessage: error && error.message ? error.message : translateAppTextLocal('请检查临时邮箱 options 接口')
                    });
                    showToast(translateAppTextLocal('临时邮箱配置加载失败'), 'warning');
                }
                return null;
            }
        }

        function renderTempEmailOptions(payload) {
            const domainSelect = document.getElementById('tempEmailDomainSelect');
            const hint = document.getElementById('tempEmailOptionsHint');
            const status = document.getElementById('tempEmailOptionsStatus');
            if (!domainSelect) return;

            const renderStatus = payload && typeof payload === 'object' && Object.prototype.hasOwnProperty.call(payload, 'status')
                ? payload.status
                : 'loaded';
            const options = renderStatus === 'loaded' && payload ? payload.options : null;
            const providerName = getTempEmailOptionsProviderName(payload && payload.providerName ? payload.providerName : null);
            const providerLabel = getTempEmailProviderDisplayLabel(providerName, options);
            const domains = Array.isArray(options?.domains) ? options.domains.filter(item => item && item.enabled !== false) : [];
            const canSelectDomainManually = supportsManualDomainSelection(options, domains);

            if (renderStatus === 'error') {
                domainSelect.disabled = true;
                domainSelect.innerHTML = `<option value="">${escapeHtml(translateAppTextLocal('域名配置加载失败'))}</option>`;
                if (hint) {
                    hint.textContent = translateAppTextLocal('无法读取当前 Provider 的域名配置。');
                }
                if (status) {
                    status.textContent = payload.errorMessage || translateAppTextLocal('请检查 /api/temp-emails/options 接口是否可用。');
                    status.style.display = 'block';
                }
                return;
            }

            const prevDomainValue = domainSelect.value;
            if (status) {
                status.textContent = '';
                status.style.display = 'none';
            }

            if (!canSelectDomainManually) {
                domainSelect.disabled = true;
                domainSelect.innerHTML = `<option value="">${escapeHtml(translateAppTextLocal('自动分配域名'))}</option>`;
                domainSelect.value = '';
                if (hint) {
                    hint.textContent = domains.length > 0
                        ? `${providerLabel}${translateAppTextLocal(' 当前由服务端自动分配域名。')}`
                        : `${providerLabel}${translateAppTextLocal(' 当前未提供可选域名，域名将由服务端自动分配。')}`;
                }
                return;
            }

            domainSelect.disabled = false;
            // BUG-07: 重建 innerHTML 前先保存当前选中值，重建后再恢复。
            // 否则每次 loadTempEmails/renderTempEmailOptions 都会把用户选好的域名重置回"自动分配"。
            domainSelect.innerHTML = [
                `<option value="">${escapeHtml(translateAppTextLocal('自动分配域名'))}</option>`,
                ...domains.map(item => `<option value="${escapeHtml(item.name)}">${escapeHtml(item.name)}</option>`)
            ].join('');
            if (prevDomainValue && domains.some(d => d.name === prevDomainValue)) {
                domainSelect.value = prevDomainValue;
            }

            if (hint) {
                hint.textContent = `${translateAppTextLocal('可用域名：')}${domains.map(item => item.name).join(' / ')}`;
            }
        }

        // 复制临时邮箱页面顶栏当前邮箱地址
        function copyTempEmailCurrent() {
            const el = document.getElementById('tempEmailCurrentName');
            if (el && el.textContent && el.textContent !== '选择一个临时邮箱') {
                copyEmail(el.textContent.trim());
            }
        }

        function getCurrentTempMailboxInfo() {
            const target = String(currentAccount || '').trim().toLowerCase();
            const mailboxes = Array.isArray(accountsCache['temp']) ? accountsCache['temp'] : [];
            return mailboxes.find(item => String(item?.email || '').trim().toLowerCase() === target) || null;
        }

        function currentTempMailboxSupports(capability) {
            const mailbox = getCurrentTempMailboxInfo();
            return Boolean(mailbox && mailbox.capabilities && mailbox.capabilities[capability]);
        }

        function currentTempMailboxCanViewSent() {
            return currentTempMailboxSupports('list_sent_messages') && currentTempMailboxSupports('send_message');
        }

        function configureTempEmailDetailToolbar(mode) {
            const inboxMode = mode === 'inbox';
            const sentMode = mode === 'sent';
            const composeMode = mode === 'compose';
            const visibility = {
                tempEmailDetailBackBtn: inboxMode || sentMode || composeMode,
                tempEmailFullscreenBtn: inboxMode || sentMode,
                tempEmailVerificationBtn: inboxMode,
                tempEmailTrustLabel: inboxMode,
                tempEmailReplyBtn: inboxMode && currentTempMailboxSupports('send_message'),
                tempEmailInboxDeleteBtn: inboxMode,
                tempEmailSentDeleteBtn: sentMode && currentTempMailboxSupports('delete_sent_message')
            };
            Object.entries(visibility).forEach(([id, visible]) => {
                const element = document.getElementById(id);
                if (element) element.style.display = visible ? '' : 'none';
            });
            const replyBtn = document.getElementById('tempEmailReplyBtn');
            if (replyBtn) {
                replyBtn.disabled = !(inboxMode && currentTempMailboxSupports('send_message') && currentEmailDetail);
            }
            const title = document.getElementById('tempEmailDetailTitle');
            if (title) {
                title.textContent = mode === 'sent'
                    ? translateAppTextLocal('已发送详情')
                    : mode === 'compose'
                        ? translateAppTextLocal('写信')
                        : translateAppTextLocal('邮件详情');
            }
        }

        function handleTempEmailDetailBack() {
            if (tempEmailViewMode === 'compose') {
                switchTempEmailView('inbox');
                return;
            }
            showEmailList();
        }

        function updateTempEmailViewControls() {
            const hasMailbox = Boolean(currentAccount && isTempEmailGroup);
            const actions = document.getElementById('tempEmailViewActions');
            if (actions) actions.style.display = hasMailbox ? 'flex' : 'none';

            const inboxTab = document.getElementById('tempEmailInboxTab');
            const sentTab = document.getElementById('tempEmailSentTab');
            const viewTabs = document.getElementById('tempEmailViewTabs') || sentTab?.parentElement;
            const composeBtn = document.getElementById('tempEmailComposeBtn');
            const refreshBtn = document.getElementById('tempEmailRefreshBtn');
            const clearSentBtn = document.getElementById('tempEmailClearSentBtn');
            const canSend = hasMailbox && currentTempMailboxSupports('send_message');
            const canShowSent = hasMailbox && currentTempMailboxCanViewSent();

            if (inboxTab) inboxTab.classList.toggle('active', tempEmailViewMode === 'inbox');
            if (viewTabs && viewTabs.classList) {
                viewTabs.classList.toggle('single-tab', !canShowSent);
            }
            if (sentTab) {
                sentTab.classList.toggle('active', canShowSent && tempEmailViewMode === 'sent');
                sentTab.disabled = !canShowSent;
                sentTab.style.display = canShowSent ? '' : 'none';
            }
            if (composeBtn) {
                composeBtn.disabled = !canSend;
                composeBtn.style.display = canSend ? '' : 'none';
            }
            const replyBtn = document.getElementById('tempEmailReplyBtn');
            if (replyBtn) {
                const canReply = canSend && tempEmailViewMode === 'inbox';
                replyBtn.style.display = canReply ? '' : 'none';
                replyBtn.disabled = !(canReply && currentEmailDetail);
            }
            if (refreshBtn) refreshBtn.style.display = hasMailbox && tempEmailViewMode !== 'compose' ? '' : 'none';
            if (clearSentBtn) {
                clearSentBtn.style.display = canShowSent && tempEmailViewMode === 'sent' && currentTempMailboxSupports('clear_sent_messages')
                    ? ''
                    : 'none';
            }
        }

        function syncCurrentTempMailboxViewControls() {
            if (!currentAccount || !isTempEmailGroup) return;
            // 能力刷新后若当前停留在已发送视图且发信能力被撤销，自动回退到收件箱，避免视图停留在已隐藏标签页
            if (tempEmailViewMode === 'sent' && !currentTempMailboxCanViewSent()) {
                switchTempEmailView('inbox');
                return;
            }
            updateTempEmailViewControls();
        }

        function syncTempEmailProviderSelect(mailboxes, runtimeProvider = '') {
            const providerSelect = document.getElementById('tempEmailProviderSelect');
            const firstProvider = Array.isArray(mailboxes) && mailboxes.length
                ? String(mailboxes[0]?.provider_name || '').trim()
                : '';
            const selectedProvider = String(providerSelect?.value || '').trim();
            const hasEduMail = Array.isArray(mailboxes) && mailboxes.some(mailbox => mailbox?.edu_mail === true);
            let targetProvider = String(runtimeProvider || firstProvider || '').trim();
            if (selectedProvider === EDU_MAIL_PROVIDER_NAME && hasEduMail) {
                targetProvider = EDU_MAIL_PROVIDER_NAME;
            } else if (selectedProvider === TEMP_EMAIL_STARRED_VIEW) {
                targetProvider = TEMP_EMAIL_STARRED_VIEW;
            }
            if (providerSelect && targetProvider && Array.from(providerSelect.options).some(option => option.value === targetProvider)) {
                providerSelect.value = targetProvider;
            }
            loadTempEmailOptions(false, targetProvider || providerSelect?.value || '');
        }

        // 静默刷新临时邮箱能力缓存，绝不触碰共享 #accountList，避免从设置页切回普通邮箱时串染列表
        async function refreshTempEmailsCacheOnly() {
            try {
                const response = await fetch('/api/temp-emails');
                const data = await response.json();
                if (!data || !data.success || !Array.isArray(data.emails)) {
                    return;
                }
                accountsCache['temp'] = data.emails;
                const group = Array.isArray(groups) ? groups.find(g => g.name === '临时邮箱') : null;
                if (group) {
                    group.account_count = data.emails.length;
                }
                const tempPage = document.getElementById('page-temp-emails');
                const isOnTempPage = Boolean(tempPage && tempPage.classList && !tempPage.classList.contains('page-hidden'));
                if (isOnTempPage && currentAccount && isTempEmailGroup) {
                    syncCurrentTempMailboxViewControls();
                }
            } catch (_) {
                // 静默降级，不打断用户当前页面
            }
        }

        // 加载临时邮箱列表
        async function loadTempEmails(forceRefresh = false) {
            const container = document.getElementById('accountList');
            const pageContainer = document.getElementById('tempEmailContainer');

            if (!forceRefresh && accountsCache['temp']) {
                syncTempEmailProviderSelect(accountsCache['temp']);
                renderTempEmailList(accountsCache['temp']);
                syncCurrentTempMailboxViewControls();
                return;
            }

            const loadingHTML = `<div class="loading-overlay"><span class="spinner"></span> ${translateAppTextLocal('加载中…')}</div>`;
            if (container) container.innerHTML = loadingHTML;
            if (pageContainer) pageContainer.innerHTML = loadingHTML;

            try {
                const response = await fetch('/api/temp-emails');
                const data = await response.json();

                if (data.success) {
                    accountsCache['temp'] = data.emails;
                    syncTempEmailProviderSelect(data.emails, data.provider_name);
                    renderTempEmailList(data.emails);
                    syncCurrentTempMailboxViewControls();

                    const group = groups.find(g => g.name === '临时邮箱');
                    if (group) {
                        group.account_count = data.emails.length;
                        renderGroupList(groups);
                    }
                }
            } catch (error) {
                const errHTML = `<div class="empty-state"><p>${translateAppTextLocal('加载失败')}</p></div>`;
                if (container) container.innerHTML = errHTML;
                if (pageContainer) pageContainer.innerHTML = errHTML;
            }
        }

        function filterTempEmails(query) {
            tempEmailSearchQuery = String(query || '').trim().toLowerCase();
            renderTempEmailList(accountsCache['temp'] || []);
        }

        function filterTempEmailsByDomain(domain) {
            tempEmailDomainFilter = String(domain || '').trim().toLowerCase();
            renderTempEmailList(accountsCache['temp'] || []);
        }

        function getTempMailboxDomain(mailbox) {
            const explicitDomain = String(mailbox?.domain || '').trim().toLowerCase();
            if (explicitDomain) return explicitDomain;
            const address = String(mailbox?.email || '');
            const atIndex = address.lastIndexOf('@');
            return atIndex >= 0 ? address.slice(atIndex + 1).trim().toLowerCase() : '';
        }

        // 按当前视图内邮箱的实际域名重建筛选下拉；已选域名不再存在时回落为全部
        function syncTempEmailDomainFilterOptions(mailboxes) {
            const domainCounts = new Map();
            mailboxes.forEach(mailbox => {
                const domain = getTempMailboxDomain(mailbox);
                if (domain) domainCounts.set(domain, (domainCounts.get(domain) || 0) + 1);
            });
            if (tempEmailDomainFilter && !domainCounts.has(tempEmailDomainFilter)) {
                tempEmailDomainFilter = '';
            }
            const select = document.getElementById('tempEmailDomainFilterSelect');
            if (select) {
                const domains = Array.from(domainCounts.keys()).sort();
                const language = typeof getUiLanguage === 'function' ? getUiLanguage() : '';
                const signature = `${language}#${mailboxes.length}#${domains.map(domain => `${domain}:${domainCounts.get(domain)}`).join('|')}`;
                // 签名未变时不重建，避免搜索输入时反复重置下拉
                if (select.dataset.signature !== signature) {
                    select.innerHTML = [
                        `<option value="">${escapeHtml(translateAppTextLocal('全部域名'))} (${mailboxes.length})</option>`,
                        ...domains.map(domain => `<option value="${escapeHtml(domain)}">${escapeHtml(domain)} (${domainCounts.get(domain)})</option>`)
                    ].join('');
                    select.dataset.signature = signature;
                }
                select.value = tempEmailDomainFilter;
            }
            return tempEmailDomainFilter;
        }

        // 渲染临时邮箱列表
        function renderTempEmailList(emails) {
            const container = document.getElementById('accountList');
            const pageContainer = document.getElementById('tempEmailContainer');
            const eduMode = isEduMailProvider();
            const starredView = !eduMode && isStarredTempEmailView();
            const providerEmails = (Array.isArray(emails) ? emails : []).filter(email => {
                if (eduMode) return email?.edu_mail === true;
                if (email?.edu_mail === true) return false;
                return !starredView || email?.starred === true;
            });
            const activeDomain = syncTempEmailDomainFilterOptions(providerEmails);
            const visibleEmails = providerEmails.filter(email => (
                (!activeDomain || getTempMailboxDomain(email) === activeDomain)
                && (!tempEmailSearchQuery || [email.email, email.backing_email].some(address => (
                    String(address || '').toLowerCase().includes(tempEmailSearchQuery)
                )))
            ));

            if (visibleEmails.length === 0) {
                const noSearchResults = Boolean((tempEmailSearchQuery || activeDomain) && providerEmails.length);
                const canCreate = !eduMode && !starredView && !noSearchResults;
                let emptyText = '暂无临时邮箱';
                let emptyIcon = '⚡';
                if (noSearchResults) {
                    emptyText = '未找到匹配的邮箱';
                } else if (eduMode) {
                    emptyText = '暂无教育邮箱';
                } else if (starredView) {
                    emptyText = '暂无收藏的邮箱';
                }
                if (eduMode) {
                    emptyIcon = '🎓';
                } else if (starredView) {
                    emptyIcon = '⭐';
                }
                const starredHint = starredView && !noSearchResults ? translateAppTextLocal('点击邮箱卡片右侧的 ☆ 即可收藏') : '';
                const emptyHint = canCreate ? translateAppTextLocal('点击按钮生成') : starredHint;
                const emptyAccountHTML = `
                    <div class="empty-state">
                        <span class="empty-icon">${emptyIcon}</span>
                        <p>${translateAppTextLocal(emptyText)}${emptyHint ? `<br>${emptyHint}` : ''}</p>
                    </div>
                `;
                const emptyPageHTML = `
                    <div class="empty-state">
                        <span class="empty-icon">📭</span>
                        <p>${translateAppTextLocal(emptyText)}${starredHint ? `<br>${starredHint}` : ''}</p>
                        ${canCreate ? `<button class="btn btn-primary temp-email-create-action" onclick="generateTempEmail()">${translateAppTextLocal('创建第一个临时邮箱')}</button>` : ''}
                    </div>
                `;
                if (container) container.innerHTML = emptyAccountHTML;
                if (pageContainer) pageContainer.innerHTML = emptyPageHTML;
                return;
            }

            const colors = ['var(--clr-accent)', 'var(--clr-jade)', 'var(--clr-primary)', '#6C5CE7', '#00B894', '#E17055'];
            const groupOptions = (Array.isArray(groups) ? groups : [])
                .filter(group => !(typeof isTempMailboxGroup === 'function' && isTempMailboxGroup(group)))
                .map(group => `<option value="${Number(group.id)}">${escapeHtml(group.name || '')}</option>`)
                .join('');

            const cardHTML = visibleEmails.map((email, idx) => {
                const initial = (email.email || '?')[0].toUpperCase();
                const color = colors[idx % colors.length];
                const eduMail = email.edu_mail === true;
                const starred = !eduMail && email.starred === true;
                const backingEmail = String(email.backing_email || '').trim();
                const identityDetails = eduMail
                    ? `
                        <div style="font-size:0.72rem;color:var(--text-muted);">${translateAppTextLocal('🎓 教育邮箱')}</div>
                        <div onclick="event.stopPropagation(); copyEmail('${escapeJs(backingEmail)}')"
                             style="font-size:0.72rem;color:var(--text-muted);cursor:pointer;overflow-wrap:anywhere;"
                             title="点击复制转发邮箱">${translateAppTextLocal('转发邮箱：')}${escapeHtml(backingEmail)}</div>
                    `
                    : `
                        <div style="font-size:0.72rem;color:var(--text-muted);">${translateAppTextLocal('⚡ 临时邮箱')}</div>
                    `;
                const starLabel = translateAppTextLocal(starred ? '取消收藏' : '收藏');
                const starButton = eduMail
                    ? ''
                    : `<button type="button" class="temp-email-star-btn${starred ? ' is-starred' : ''}" aria-pressed="${starred}"
                            onclick="event.stopPropagation(); toggleTempEmailStar('${escapeJs(email.email)}', this)"
                            title="${starLabel}" aria-label="${starLabel}">${starred ? '★' : '☆'}</button>`;
                const actions = eduMail
                    ? `
                        <button class="btn btn-sm btn-accent" onclick="event.stopPropagation(); copyVerificationInfo('${escapeJs(email.email)}', this, { source: 'temp' })" title="提取验证码" style="font-size:0.72rem;padding:2px 8px;">🔑 验证码</button>
                        <button class="btn-icon" onclick="event.stopPropagation(); copyEmail('${escapeJs(email.email)}')" title="复制教育邮箱">📋</button>
                    `
                    : `
                        <select class="form-input" style="width:110px;padding:2px 5px;font-size:0.72rem;" title="所属分组"
                            onclick="event.stopPropagation()"
                            onchange="event.stopPropagation(); updateTempEmailGroup('${escapeJs(email.email)}', this.value)">
                            <option value="">临时邮箱</option>
                            ${groupOptions.replace(`value="${Number(email.group_id)}"`, `value="${Number(email.group_id)}" selected`)}
                        </select>
                        <button class="btn btn-sm btn-accent" onclick="event.stopPropagation(); copyVerificationInfo('${escapeJs(email.email)}', this, { source: 'temp' })" title="提取验证码" style="font-size:0.72rem;padding:2px 8px;">🔑 验证码</button>
                        <button class="btn-icon" onclick="event.stopPropagation(); copyEmail('${escapeJs(email.email)}')" title="复制">📋</button>
                        <button class="btn-icon" onclick="event.stopPropagation(); clearTempEmailMessages('${escapeJs(email.email)}')" title="清空">🧹</button>
                        <button class="btn-icon" onclick="event.stopPropagation(); deleteTempEmail('${escapeJs(email.email)}')" title="删除" style="color:var(--clr-danger);">🗑️</button>
                    `;
                return `
                <div class="account-card ${currentAccount === email.email ? 'active' : ''}"
                     onclick="selectTempEmail('${escapeJs(email.email)}')">
                    <div class="account-card-top">
                        <div class="account-avatar" style="background:${color};">${initial}</div>
                        <div class="account-info">
                            <div class="account-email" onclick="event.stopPropagation(); copyEmail('${escapeJs(email.email)}')" style="cursor:pointer;" title="点击复制">${escapeHtml(email.email)}</div>
                            ${identityDetails}
                         </div>
                        ${starButton}
                    </div>
                    <div class="account-card-bottom">
                        <div class="account-actions">
                            ${actions}
                        </div>
                    </div>
                </div>
            `}).join('');

            if (container) container.innerHTML = cardHTML;
            if (pageContainer) pageContainer.innerHTML = cardHTML;
        }

        async function requestTempEmailOrganization(email, payload) {
            const response = await fetch(`/api/temp-emails/${encodeURIComponent(email)}/organization`, {
                method: 'PATCH',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });
            const data = await response.json();
            if (!response.ok || !data.success) throw new Error(data.message || '更新临时邮箱失败');
            return data;
        }

        async function saveTempEmailOrganization(email, groupId, tagIds) {
            await requestTempEmailOrganization(email, { group_id: groupId || null, tag_ids: tagIds || [] });
            delete accountsCache['temp'];
            await loadTempEmails(true);
            if (typeof loadGroups === 'function') await loadGroups();
        }

        function findTempMailbox(email) {
            return (accountsCache['temp'] || []).find(item => String(item.email).toLowerCase() === String(email).toLowerCase());
        }

        async function updateTempEmailGroup(email, groupId) {
            const mailbox = findTempMailbox(email) || {};
            try {
                await saveTempEmailOrganization(email, groupId, (mailbox.tags || []).map(tag => Number(tag.id)));
                showToast('临时邮箱分组已更新', 'success');
            } catch (error) {
                showToast(error.message || '更新分组失败', 'error');
            }
        }

        // 临时邮箱列表当前是否可见：临时邮箱页，或普通邮箱页正展示临时邮箱分组
        function isTempEmailListVisible() {
            const isPageVisible = (pageId) => {
                const page = document.getElementById(pageId);
                return Boolean(page && page.classList && !page.classList.contains('page-hidden'));
            };
            if (isPageVisible('page-temp-emails')) return true;
            if (!isPageVisible('page-mailbox')) return false;
            const activeGroup = Array.isArray(groups) && typeof currentGroupId !== 'undefined'
                ? groups.find(group => group.id === currentGroupId)
                : null;
            return Boolean(activeGroup && typeof isTempMailboxGroup === 'function' && isTempMailboxGroup(activeGroup));
        }

        // 收藏只提交 starred 字段（后端按字段局部更新），成功后更新缓存并重绘，不整表重载
        async function toggleTempEmailStar(email, buttonElement = null) {
            const mailbox = findTempMailbox(email);
            if (!mailbox || mailbox.edu_mail === true) return;
            const nextStarred = mailbox.starred !== true;
            if (buttonElement) buttonElement.disabled = true;
            try {
                const data = await requestTempEmailOrganization(email, { starred: nextStarred });
                const savedStarred = data.mailbox && typeof data.mailbox.starred === 'boolean'
                    ? data.mailbox.starred
                    : nextStarred;
                // 请求期间缓存可能已被整表刷新替换，按地址重新定位后再写回
                const latestMailbox = findTempMailbox(email);
                if (latestMailbox) latestMailbox.starred = savedStarred;
                // 用户已切到其他分组/页面时不重绘，避免覆盖共享 #accountList
                if (isTempEmailListVisible()) {
                    renderTempEmailList(accountsCache['temp'] || []);
                }
            } catch (error) {
                if (buttonElement && document.body.contains(buttonElement)) buttonElement.disabled = false;
                showToast(error.message || translateAppTextLocal('更新收藏失败'), 'error');
            }
        }

        // 生成临时邮箱
        function onTempEmailProviderChange(selectedProvider) {
            const readOnlyView = configureTempEmailProviderControls(selectedProvider);
            if (!readOnlyView) {
                loadTempEmailOptions(false, selectedProvider);
            }
            renderTempEmailList(accountsCache['temp'] || []);
        }

        async function generateTempEmail() {
            if (isEduMailProvider()) {
                showToast(translateAppTextLocal('教育邮箱由转发配置管理，不能在此创建'), 'warning');
                return;
            }
            if (isStarredTempEmailView()) {
                showToast(translateAppTextLocal('收藏视图仅用于筛选，请切换到具体 Provider 后创建'), 'warning');
                return;
            }
            try {
                const prefixInput = document.getElementById('tempEmailPrefixInput');
                const domainSelect = document.getElementById('tempEmailDomainSelect');
                const providerSelect = document.getElementById('tempEmailProviderSelect');
                const payload = {};
                if (prefixInput && prefixInput.value.trim()) {
                    payload.prefix = prefixInput.value.trim();
                }
                if (domainSelect && domainSelect.value.trim() && !domainSelect.disabled) {
                    payload.domain = domainSelect.value.trim();
                }
                if (providerSelect && providerSelect.value.trim()) {
                    payload.provider_name = providerSelect.value.trim();
                }
                showToast('正在生成临时邮箱…', 'info');
                const response = await fetch('/api/temp-emails/generate', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(payload)
                });

                const data = await response.json();

                if (data.success) {
                    showToast(`临时邮箱已生成: ${data.email}`, 'success');
                    if (prefixInput) prefixInput.value = '';
                    delete accountsCache['temp'];
                    // BUG-06: 不调用 loadGroups()，因为 loadTempEmails 内部已更新分组徽章。
                    // loadGroups() 在 currentGroupId 为 null 时会触发 selectGroup()，
                    // 进而清空 currentAccount，导致当前选中临时邮箱被意外重置。
                    loadTempEmails(true);
                } else {
                    handleApiError(data, '生成临时邮箱失败');
                }
            } catch (error) {
                showToast('生成临时邮箱失败', 'error');
            }
        }

        // 选择临时邮箱
        function selectTempEmail(email) {
            // BUG-05: 切换到临时邮箱前停止所有轮询，避免轮询把 currentAccount 误当作普通邮箱去拉取。
            if (typeof stopAllPolls === 'function') {
                stopAllPolls();
            }

            currentAccount = email;
            isTempEmailGroup = true;
            currentEmailDetail = null;
            isTrustedMode = false;
            tempEmailViewMode = 'inbox';
            tempEmailSentItems = [];
            tempComposeAttachments = [];
            tempComposeReplyHeaders = null;
            tempComposeIsReplyDraft = false;
            tempEmailSentRequestSeq++;
            tempEmailComposeSeq++;

            // Update mailbox page bar (if visible)
            const bar = document.getElementById('currentAccountBar');
            if (bar) bar.style.display = '';
            const emailLabel = document.getElementById('currentAccountEmail');
            if (emailLabel) emailLabel.textContent = getUiLanguage() === 'en' ? `${email} (Temp)` : `${email} (临时)`;

            // Update active state on all account cards
            document.querySelectorAll('.account-card').forEach(item => {
                item.classList.remove('active');
                const emailEl = item.querySelector('.account-email');
                if (emailEl && emailEl.textContent.trim().toLowerCase() === String(email).trim().toLowerCase()) {
                    item.classList.add('active');
                }
            });

            // Update temp-emails independent page header
            const tempName = document.getElementById('tempEmailCurrentName');
            if (tempName) tempName.textContent = email;
            const tempRefreshBtn = document.getElementById('tempEmailRefreshBtn');
            if (tempRefreshBtn) tempRefreshBtn.style.display = '';
            updateTempEmailViewControls();
            configureTempEmailDetailToolbar('inbox');

            // Hide folder tabs (temp emails don't support folders)
            const folderTabs = document.getElementById('folderTabs');
            if (folderTabs) folderTabs.style.display = 'none';

            // Show loading in message area (prefer temp-emails page container)
            const tempMsgList = document.getElementById('tempEmailMessageList');
            const emailList = document.getElementById('emailList');
            const loadingHTML = '<div class="loading-overlay"><span class="spinner"></span></div>';

            if (tempMsgList) tempMsgList.innerHTML = loadingHTML;
            if (emailList) {
                emailList.innerHTML = loadingHTML;
            }

            if (typeof resetEmailDetailState === 'function') {
                resetEmailDetailState({ source: 'temp' });
            }
            if (typeof setTempDetailFocus === 'function') {
                setTempDetailFocus(false);
            }
            if (typeof hideEmailDetailContainer === 'function') {
                hideEmailDetailContainer({ source: 'temp' });
            }
            const count = document.getElementById('emailCount');
            if (count) count.textContent = '';
            const tag = document.getElementById('methodTag');
            if (tag) tag.style.display = 'none';

            // Auto-fetch messages
            loadTempEmailMessages(email);
        }

        function switchTempEmailView(mode) {
            const normalizedMode = mode === 'sent' ? 'sent' : 'inbox';
            if (!currentAccount || !isTempEmailGroup) {
                showToast(translateAppTextLocal('请先选择一个临时邮箱'), 'warning');
                return;
            }
            if (normalizedMode === 'sent' && !currentTempMailboxCanViewSent()) {
                showToast(translateAppTextLocal('当前临时邮箱不支持发件箱'), 'warning');
                return;
            }

            tempEmailViewMode = normalizedMode;
            tempComposeAttachments = [];
            tempComposeReplyHeaders = null;
            tempComposeIsReplyDraft = false;
            tempEmailMessagesRequestSeq++;
            tempEmailDetailRequestSeq++;
            tempEmailSentRequestSeq++;
            tempEmailComposeSeq++;
            currentEmailDetail = null;
            updateTempEmailViewControls();
            configureTempEmailDetailToolbar(normalizedMode);
            if (typeof resetEmailDetailState === 'function') {
                resetEmailDetailState({ source: 'temp' });
            }
            if (typeof setTempDetailFocus === 'function') {
                setTempDetailFocus(false);
            }
            if (normalizedMode === 'sent') {
                loadTempEmailSentMessages(currentAccount);
            } else {
                loadTempEmailMessages(currentAccount);
            }
        }

        function refreshCurrentTempEmailView() {
            if (!currentAccount || !isTempEmailGroup) return;
            if (tempEmailViewMode === 'sent') {
                loadTempEmailSentMessages(currentAccount);
            } else if (tempEmailViewMode === 'inbox') {
                loadTempEmailMessages(currentAccount);
            }
        }

        function replyTempEmailMessage() {
            if (!currentAccount || !isTempEmailGroup) {
                showToast(translateAppTextLocal('请先选择一个临时邮箱'), 'warning');
                return;
            }
            if (!currentTempMailboxSupports('send_message')) {
                showToast(translateAppTextLocal('当前临时邮箱域名未启用发信'), 'warning');
                return;
            }
            if (tempEmailViewMode !== 'inbox' || !currentEmailDetail) {
                showToast(translateAppTextLocal('请先选择要回复的邮件'), 'warning');
                return;
            }
            const recipient = parseTempReplyRecipient(currentEmailDetail);
            const subject = formatTempReplySubject(currentEmailDetail.subject);
            const content = buildTempReplyQuote(currentEmailDetail);
            const replyHeaders = buildTempReplyHeaders(currentEmailDetail);
            openTempEmailComposeWithDraft({
                to_email: recipient.email,
                to_name: recipient.name,
                subject,
                content,
                replyHeaders,
                isReply: true
            });
        }

        function openTempEmailCompose() {
            return openTempEmailComposeWithDraft(null);
        }

        function openTempEmailComposeWithDraft(replyDraft = null) {
            if (!currentAccount || !isTempEmailGroup) {
                showToast(translateAppTextLocal('请先选择一个临时邮箱'), 'warning');
                return;
            }
            if (!currentTempMailboxSupports('send_message')) {
                showToast(translateAppTextLocal('当前临时邮箱域名未启用发信'), 'warning');
                return;
            }

            const isReply = Boolean(replyDraft && replyDraft.isReply);
            tempEmailViewMode = 'compose';
            tempComposeAttachments = [];
            tempComposeReplyHeaders = isReply && replyDraft.replyHeaders ? { ...replyDraft.replyHeaders } : null;
            tempComposeIsReplyDraft = isReply;
            tempEmailMessagesRequestSeq++;
            tempEmailDetailRequestSeq++;
            tempEmailSentRequestSeq++;
            tempEmailComposeSeq++;
            currentEmailDetail = null;
            updateTempEmailViewControls();
            configureTempEmailDetailToolbar('compose');
            const detailTitle = document.getElementById('tempEmailDetailTitle');
            if (detailTitle && isReply) {
                detailTitle.textContent = translateAppTextLocal('回复邮件');
            }
            if (typeof showEmailDetailContainer === 'function') {
                showEmailDetailContainer({ source: 'temp' });
            }
            if (typeof setTempDetailFocus === 'function') {
                setTempDetailFocus(true);
            }
            if (typeof setEmailDetailToolbarVisibility === 'function') {
                setEmailDetailToolbarVisibility(true, { source: 'temp' });
            }

            const list = document.getElementById('tempEmailMessageList');
            if (list) {
                list.innerHTML = `<div class="empty-state"><span class="empty-icon">${isReply ? '↩' : '✉'}</span><p>${translateAppTextLocal(isReply ? '正在回复邮件' : '正在写信')}</p></div>`;
            }
            const detail = document.getElementById('tempEmailDetail');
            if (!detail) return;
            const replyBannerHtml = tempComposeReplyHeaders && tempComposeReplyHeaders.in_reply_to
                ? `<div class="temp-mail-compose-reply-banner" id="tempComposeReplyBanner">↩ ${translateAppTextLocal('已关联原邮件会话（将自动携带 In-Reply-To / References 线索头）')}</div>`
                : '';
            detail.innerHTML = `
                <form class="temp-mail-compose" onsubmit="sendTempEmailMessage(event)">
                    ${replyBannerHtml}
                    <div class="temp-mail-compose-grid">
                        <div class="form-group">
                            <label class="form-label" for="tempComposeFrom">${translateAppTextLocal('发件邮箱')}</label>
                            <input class="form-input" id="tempComposeFrom" value="${escapeTempHtmlAttr(currentAccount)}" readonly>
                        </div>
                        <div class="form-group">
                            <label class="form-label" for="tempComposeFromName">${translateAppTextLocal('发件人名称')}</label>
                            <input class="form-input" id="tempComposeFromName" maxlength="200">
                        </div>
                        <div class="form-group">
                            <label class="form-label" for="tempComposeTo">${translateAppTextLocal('收件邮箱')}</label>
                            <input class="form-input" id="tempComposeTo" type="email" maxlength="320" required autocomplete="off">
                        </div>
                        <div class="form-group">
                            <label class="form-label" for="tempComposeToName">${translateAppTextLocal('收件人名称')}</label>
                            <input class="form-input" id="tempComposeToName" maxlength="200">
                        </div>
                    </div>
                    <div class="form-group">
                        <label class="form-label" for="tempComposeSubject">${translateAppTextLocal('主题')}</label>
                        <input class="form-input" id="tempComposeSubject" maxlength="500" required>
                    </div>
                    <div class="form-group">
                        <label class="form-label" for="tempComposeFormat">${translateAppTextLocal('正文格式')}</label>
                        <select class="form-input" id="tempComposeFormat">
                            <option value="text">${translateAppTextLocal('纯文本')}</option>
                            <option value="html">HTML</option>
                        </select>
                    </div>
                    <div class="form-group">
                        <label class="form-label" for="tempComposeContent">${translateAppTextLocal('正文')}</label>
                        <textarea class="form-input" id="tempComposeContent" maxlength="500000" required></textarea>
                    </div>
                    <div class="form-group temp-mail-compose-attachments">
                        <label class="form-label">${translateAppTextLocal('附件')}</label>
                        <input class="temp-mail-file-input-hidden" id="tempComposeAttachments" type="file" multiple onchange="handleTempComposeAttachmentSelect(event)">
                        <div class="temp-mail-compose-attachments-bar">
                            <button type="button" class="btn btn-sm btn-ghost temp-mail-attachment-trigger" id="tempComposeAttachBtn" onclick="triggerTempComposeAttachmentPicker()">📎 ${translateAppTextLocal('添加附件')}</button>
                            <span class="temp-mail-compose-attachments-hint">${translateAppTextLocal('最多 5 个，单文件 ≤ 10 MB，总计 ≤ 15 MB')}</span>
                        </div>
                        <div class="temp-mail-attachment-list" id="tempComposeAttachmentList" style="display:none;"></div>
                    </div>
                    <div class="temp-mail-compose-actions">
                        <button type="button" class="btn btn-ghost" onclick="switchTempEmailView('inbox')">${translateAppTextLocal('取消')}</button>
                        <button type="submit" class="btn btn-primary" id="tempComposeSendBtn">${translateAppTextLocal('发送')}</button>
                    </div>
                </form>
            `;
            const toInput = document.getElementById('tempComposeTo');
            const toNameInput = document.getElementById('tempComposeToName');
            const subjectInput = document.getElementById('tempComposeSubject');
            const formatSelect = document.getElementById('tempComposeFormat');
            const contentInput = document.getElementById('tempComposeContent');
            if (isReply) {
                if (formatSelect) {
                    // 含原文纯文本引用的回复草稿固定使用纯文本发送，防止原邮件文本标记在切 HTML 后被激活
                    formatSelect.value = 'text';
                    formatSelect.disabled = true;
                }
                if (toInput && replyDraft.to_email) toInput.value = replyDraft.to_email;
                if (toNameInput && replyDraft.to_name) toNameInput.value = replyDraft.to_name;
                if (subjectInput && replyDraft.subject) subjectInput.value = replyDraft.subject;
                if (contentInput && replyDraft.content) contentInput.value = replyDraft.content;
                if (replyDraft.to_email && contentInput) {
                    if (typeof contentInput.focus === 'function') contentInput.focus();
                    if (typeof contentInput.setSelectionRange === 'function') contentInput.setSelectionRange(0, 0);
                } else if (toInput && typeof toInput.focus === 'function') {
                    toInput.focus();
                }
            } else {
                if (formatSelect) {
                    formatSelect.disabled = false;
                }
                if (toInput && typeof toInput.focus === 'function') {
                    toInput.focus();
                }
            }
            updateTempComposeAttachmentTrigger();
        }

        async function sendTempEmailMessage(event) {
            event.preventDefault();
            if (!currentAccount || !isTempEmailGroup || tempEmailViewMode !== 'compose') return;
            // 在读取大附件前捕获发件邮箱与写信代际，防止切换邮箱或重开草稿导致错发/误清
            const mailboxEmail = String(currentAccount || '').trim();
            if (!mailboxEmail) return;
            const composeSeq = tempEmailComposeSeq;
            const isSameComposeSession = () => (
                composeSeq === tempEmailComposeSeq
                && isTempEmailGroup
                && String(currentAccount || '').trim() === mailboxEmail
                && tempEmailViewMode === 'compose'
            );
            const sendButton = document.getElementById('tempComposeSendBtn');
            if (isTempComposeSending() || (sendButton && sendButton.disabled)) return;
            const selectedFiles = tempComposeAttachments.slice();
            if (selectedFiles.length > TEMP_COMPOSE_MAX_ATTACHMENTS) {
                showToast(translateAppTextLocal('最多只能添加 5 个附件'), 'warning');
                return;
            }
            let totalBytes = 0;
            for (const file of selectedFiles) {
                if (!file.size || file.size <= 0) {
                    showToast(`${file.name}: ${translateAppTextLocal('空文件无法作为附件发送')}`, 'warning');
                    return;
                }
                if (file.size > TEMP_COMPOSE_MAX_SINGLE_BYTES) {
                    showToast(`${file.name}: ${translateAppTextLocal('单个附件不能超过 10 MB')}`, 'warning');
                    return;
                }
                const ext = getTempAttachmentExtension(file.name);
                if (ext && TEMP_COMPOSE_BLOCKED_EXTENSIONS.has(ext)) {
                    showToast(`${file.name}: ${translateAppTextLocal('不支持发送该类型附件')} (${ext})`, 'warning');
                    return;
                }
                totalBytes += file.size;
                if (totalBytes > TEMP_COMPOSE_MAX_TOTAL_BYTES) {
                    showToast(translateAppTextLocal('附件总大小不能超过 15 MB'), 'warning');
                    return;
                }
            }
            const replyHeadersSnapshot = tempComposeReplyHeaders ? { ...tempComposeReplyHeaders } : null;
            const isReplyDraftSnapshot = tempComposeIsReplyDraft;
            const payload = {
                from_name: String(document.getElementById('tempComposeFromName')?.value || '').trim(),
                to_email: String(document.getElementById('tempComposeTo')?.value || '').trim(),
                to_name: String(document.getElementById('tempComposeToName')?.value || '').trim(),
                subject: String(document.getElementById('tempComposeSubject')?.value || '').trim(),
                content: String(document.getElementById('tempComposeContent')?.value || ''),
                is_html: isReplyDraftSnapshot ? false : document.getElementById('tempComposeFormat')?.value === 'html'
            };
            if (replyHeadersSnapshot && replyHeadersSnapshot.in_reply_to) {
                payload.in_reply_to = replyHeadersSnapshot.in_reply_to;
            }
            if (replyHeadersSnapshot && replyHeadersSnapshot.references) {
                payload.references = replyHeadersSnapshot.references;
            }
            tempComposeSendingSeq = composeSeq;
            if (sendButton) {
                sendButton.disabled = true;
                sendButton.textContent = translateAppTextLocal('发送中...');
            }
            const attachmentInput = document.getElementById('tempComposeAttachments');
            if (attachmentInput) {
                attachmentInput.disabled = true;
            }
            renderTempComposeAttachmentList();
            try {
                if (selectedFiles.length > 0) {
                    const encodedAttachments = [];
                    for (const file of selectedFiles) {
                        const base64Content = await readFileAsPureBase64(file);
                        const item = {
                            filename: String(file.name || '').trim(),
                            content: base64Content
                        };
                        if (file.type) {
                            item.content_type = String(file.type).trim();
                        }
                        encodedAttachments.push(item);
                    }
                    payload.attachments = encodedAttachments;
                }
                const response = await fetch(`/api/temp-emails/${encodeURIComponent(mailboxEmail)}/send`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(payload)
                });
                let data = null;
                try {
                    data = await response.json();
                } catch (_) {
                    data = null;
                }
                if (!response.ok || !data || !data.success) {
                    if (!isSameComposeSession()) {
                        let backgroundError = translateAppTextLocal('发送失败');
                        if (data) {
                            const errObj = data.error || data;
                            if (window.resolveApiErrorMessage) {
                                backgroundError = window.resolveApiErrorMessage(errObj, '发送失败', 'Send failed');
                            } else if (typeof errObj === 'string') {
                                backgroundError = translateAppTextLocal(errObj);
                            } else if (errObj && errObj.message) {
                                backgroundError = String(errObj.message);
                            }
                        } else if (response.status === 413) {
                            backgroundError = translateAppTextLocal('请求体过大，请精简附件大小（总计不超过 15 MB）');
                        }
                        showToast(`${mailboxEmail}: ${backgroundError}`, 'error');
                        return;
                    }
                    if (data) {
                        handleApiError(data, '发送失败');
                    } else if (response.status === 413) {
                        showToast(translateAppTextLocal('请求体过大，请精简附件大小（总计不超过 15 MB）'), 'error');
                    } else {
                        showToast(translateAppTextLocal('发送失败'), 'error');
                    }
                    return;
                }
                if (isSameComposeSession()) {
                    showToast(translateAppTextLocal('邮件已发送'), 'success');
                    tempComposeAttachments = [];
                    tempComposeReplyHeaders = null;
                    tempComposeIsReplyDraft = false;
                    switchTempEmailView(currentTempMailboxCanViewSent() ? 'sent' : 'inbox');
                } else {
                    showToast(`${mailboxEmail}: ${translateAppTextLocal('邮件已发送')}`, 'success');
                }
            } catch (error) {
                const errMsg = error && error.message ? error.message : translateAppTextLocal('发送失败');
                if (isSameComposeSession()) {
                    showToast(errMsg, 'error');
                } else {
                    showToast(`${mailboxEmail}: ${errMsg}`, 'error');
                }
            } finally {
                if (tempComposeSendingSeq === composeSeq) {
                    tempComposeSendingSeq = 0;
                }
                if (isSameComposeSession()) {
                    if (sendButton && document.body.contains(sendButton)) {
                        sendButton.disabled = false;
                        sendButton.textContent = translateAppTextLocal('发送');
                    }
                    const currentAttachmentInput = document.getElementById('tempComposeAttachments');
                    if (currentAttachmentInput) {
                        currentAttachmentInput.disabled = false;
                    }
                    renderTempComposeAttachmentList();
                }
            }
        }

        // 清空临时邮箱的所有邮件
        async function clearTempEmailMessages(email) {
            if (!confirm(`确定要清空临时邮箱 ${email} 的所有邮件吗？`)) {
                return;
            }

            try {
                const response = await fetch(`/api/temp-emails/${encodeURIComponent(email)}/clear`, {
                    method: 'DELETE'
                });

                const data = await response.json();

                if (data.success) {
                    showToast(translateAppTextLocal('邮件已清空'), 'success');

                    // 如果当前选中的就是这个邮箱，清空邮件列表
                    if (currentAccount === email) {
                        currentEmails = [];
                        currentEmailDetail = null;
                        const emailCount = document.getElementById('emailCount');
                        if (emailCount) {
                            emailCount.textContent = '(0)';
                        }
                        const emptyStateHTML = `
                            <div class="empty-state">
                                <span class="empty-icon">📭</span><p>${translateAppTextLocal('收件箱为空')}</p>
                            </div>
                        `;
                        const emailList = document.getElementById('emailList');
                        const tempMessageList = document.getElementById('tempEmailMessageList');
                        if (emailList) emailList.innerHTML = emptyStateHTML;
                        if (tempMessageList) tempMessageList.innerHTML = emptyStateHTML;
                        if (typeof resetEmailDetailState === 'function') {
                            resetEmailDetailState({ source: 'temp' });
                        }
                    }
                } else {
                    handleApiError(data, '清空临时邮箱失败');
                }
            } catch (error) {
                showToast(translateAppTextLocal('清空失败'), 'error');
            }
        }

        // 删除临时邮箱
        async function deleteTempEmail(email) {
            if (!confirm(`确定要删除临时邮箱 ${email} 吗？\n该邮箱的所有邮件也将被删除。`)) {
                return;
            }

            try {
                const response = await fetch(`/api/temp-emails/${encodeURIComponent(email)}`, {
                    method: 'DELETE'
                });

                const data = await response.json();

                if (data.success) {
                    showToast('临时邮箱已删除', 'success');
                    delete accountsCache['temp'];

                    if (currentAccount === email) {
                        currentAccount = null;
                        currentEmails = [];
                        currentEmailDetail = null;
                        isTrustedMode = false;
                        tempEmailViewMode = 'inbox';
                        tempEmailSentItems = [];
                        tempComposeAttachments = [];
                        tempComposeReplyHeaders = null;
                        tempComposeIsReplyDraft = false;
                        tempEmailMessagesRequestSeq++;
                        tempEmailDetailRequestSeq++;
                        tempEmailSentRequestSeq++;
                        tempEmailComposeSeq++;
                        const currentAccountBar = document.getElementById('currentAccountBar');
                        if (currentAccountBar) currentAccountBar.style.display = 'none';
                        const emptyMailboxHTML = `
                            <div class="empty-state">
                                <span class="empty-icon">📬</span><p>请从左侧选择一个邮箱账号</p>
                            </div>
                        `;
                        const emailList = document.getElementById('emailList');
                        if (emailList) emailList.innerHTML = emptyMailboxHTML;
                        const tempMessageList = document.getElementById('tempEmailMessageList');
                        if (tempMessageList) {
                            tempMessageList.innerHTML = `
                                <div class="empty-state">
                                    <span class="empty-icon">📬</span>
                                    <p>选择一个临时邮箱查看邮件</p>
                                </div>
                            `;
                        }
                        const tempName = document.getElementById('tempEmailCurrentName');
                        if (tempName) tempName.textContent = translateAppTextLocal('选择一个临时邮箱');
                        const tempRefreshBtn = document.getElementById('tempEmailRefreshBtn');
                        if (tempRefreshBtn) tempRefreshBtn.style.display = 'none';
                        updateTempEmailViewControls();
                        configureTempEmailDetailToolbar('inbox');
                        if (typeof resetEmailDetailState === 'function') {
                            resetEmailDetailState({ source: 'temp' });
                        }
                    }

                    loadTempEmails(true);
                    // BUG-06: 同 generateTempEmail，不调用 loadGroups()，
                    // 避免 currentGroupId 为 null 时触发 selectGroup() 清空 currentAccount。
                } else {
                    handleApiError(data, '删除临时邮箱失败');
                }
            } catch (error) {
                showToast('删除失败', 'error');
            }
        }

        // 加载临时邮箱的邮件
        async function loadTempEmailMessages(email) {
            const container = document.getElementById('emailList');
            const tempContainer = document.getElementById('tempEmailMessageList');
            const loadingHTML = '<div class="loading-overlay"><span class="spinner"></span></div>';

            // BUG-05: stale request guard
            const requestSeq = ++tempEmailMessagesRequestSeq;
            const targetEmail = String(email || '').trim();

            currentEmailDetail = null;
            if (typeof resetEmailDetailState === 'function') {
                resetEmailDetailState({ source: 'temp' });
            }

            if (container) container.innerHTML = loadingHTML;
            if (tempContainer) tempContainer.innerHTML = loadingHTML;

            // 禁用按钮
            const refreshBtn = document.getElementById('tempEmailRefreshBtn');
            if (refreshBtn) {
                refreshBtn.disabled = true;
                refreshBtn.textContent = '…';
            }

            try {
                const response = await fetch(`/api/temp-emails/${encodeURIComponent(targetEmail)}/messages`);
                const data = await response.json();

                // 丢弃旧请求：用户已切换到其它邮箱或新请求已发起
                if (requestSeq !== tempEmailMessagesRequestSeq || currentAccount !== targetEmail || tempEmailViewMode !== 'inbox') {
                    return;
                }

                if (data.success) {
                    currentEmails = data.emails;

                    const methodTag = document.getElementById('methodTag');
                    if (methodTag) {
                        methodTag.textContent = 'Temp Mail';
                        methodTag.style.display = 'inline';
                        methodTag.style.backgroundColor = '#00bcf2';
                        methodTag.style.color = 'white';
                    }

                    const emailCount = document.getElementById('emailCount');
                    if (emailCount) emailCount.textContent = `(${data.count})`;

                    // Render to mailbox emailList
                    renderEmailList(data.emails);

                    // Also render to temp-emails page container
                    if (tempContainer) {
                        renderTempEmailMessageList(tempContainer, data.emails);
                    }
                } else {
                    handleApiError(data, '加载临时邮件失败');
                    const errHTML = `<div class="empty-state"><span class="empty-icon">⚠️</span><p>${window.resolveApiErrorMessage ? window.resolveApiErrorMessage(data.error || data, '加载失败', 'Load failed') : (data.error && data.error.message ? data.error.message : '加载失败')}</p></div>`;
                    if (container) container.innerHTML = errHTML;
                    if (tempContainer) tempContainer.innerHTML = errHTML;
                }
            } catch (error) {
                if (requestSeq !== tempEmailMessagesRequestSeq || currentAccount !== targetEmail || tempEmailViewMode !== 'inbox') {
                    return;
                }
                const errHTML = '<div class="empty-state"><span class="empty-icon">⚠️</span><p>网络错误，请重试</p></div>';
                if (container) container.innerHTML = errHTML;
                if (tempContainer) tempContainer.innerHTML = errHTML;
            } finally {
                if (refreshBtn) {
                    // 仅当前最新请求结束时才恢复按钮状态，避免旧请求提前解锁。
                    if (requestSeq === tempEmailMessagesRequestSeq) {
                        refreshBtn.disabled = false;
                        refreshBtn.textContent = '↻';
                        refreshBtn.title = translateAppTextLocal('刷新');
                    }
                }
            }
        }

        async function loadTempEmailSentMessages(email) {
            const container = document.getElementById('tempEmailMessageList');
            const requestSeq = ++tempEmailSentRequestSeq;
            const targetEmail = String(email || '').trim();
            const refreshBtn = document.getElementById('tempEmailRefreshBtn');
            currentEmailDetail = null;
            if (typeof resetEmailDetailState === 'function') {
                resetEmailDetailState({ source: 'temp' });
            }
            configureTempEmailDetailToolbar('sent');
            if (container) container.innerHTML = '<div class="loading-overlay"><span class="spinner"></span></div>';
            if (refreshBtn) {
                refreshBtn.disabled = true;
                refreshBtn.textContent = '…';
            }

            try {
                const response = await fetch(`/api/temp-emails/${encodeURIComponent(targetEmail)}/sent?limit=100&offset=0`);
                const data = await response.json();
                if (requestSeq !== tempEmailSentRequestSeq || currentAccount !== targetEmail || tempEmailViewMode !== 'sent') {
                    return;
                }
                if (!response.ok || !data.success) {
                    handleApiError(data, '加载发件箱失败');
                    if (container) {
                        container.innerHTML = `<div class="empty-state"><span class="empty-icon">⚠️</span><p>${window.resolveApiErrorMessage ? window.resolveApiErrorMessage(data.error || data, '加载失败', 'Load failed') : translateAppTextLocal('加载失败')}</p></div>`;
                    }
                    return;
                }
                tempEmailSentItems = Array.isArray(data.sent_items) ? data.sent_items : [];
                renderTempEmailSentMessageList(container, tempEmailSentItems);
            } catch (error) {
                if (requestSeq !== tempEmailSentRequestSeq || currentAccount !== targetEmail || tempEmailViewMode !== 'sent') {
                    return;
                }
                if (container) {
                    container.innerHTML = `<div class="empty-state"><span class="empty-icon">⚠️</span><p>${translateAppTextLocal('网络错误，请重试')}</p></div>`;
                }
            } finally {
                if (refreshBtn && requestSeq === tempEmailSentRequestSeq) {
                    refreshBtn.disabled = false;
                    refreshBtn.textContent = '↻';
                    refreshBtn.title = translateAppTextLocal('刷新');
                }
            }
        }

        function renderTempEmailSentMessageList(container, items) {
            if (!container) return;
            if (!items || items.length === 0) {
                container.innerHTML = `<div class="empty-state"><span class="empty-icon">✉</span><p>${translateAppTextLocal('暂无已发送邮件')}</p></div>`;
                return;
            }
            container.innerHTML = items.map((item, index) => {
                const attachmentCount = Array.isArray(item.attachments) ? item.attachments.length : 0;
                const attachmentBadge = attachmentCount > 0 ? ` · 📎 ${attachmentCount}` : '';
                return `
                <div class="email-item" onclick="showTempEmailSentDetail(${index})">
                    <div class="email-subject">${escapeHtml(item.subject || translateAppTextLocal('无主题'))}</div>
                    <div class="email-from">${escapeHtml(item.to || item.to_email || translateAppTextLocal('未知收件人'))}</div>
                    <div class="email-preview">${escapeHtml(String(item.content || '').substring(0, 80))}</div>
                    <div class="email-date">${escapeHtml(item.created_at || '')}${attachmentBadge}</div>
                </div>
            `;
            }).join('');
        }

        function showTempEmailSentDetail(index) {
            if (tempEmailViewMode !== 'sent') return;
            const item = tempEmailSentItems[index];
            if (!item) return;
            document.querySelectorAll('#tempEmailMessageList .email-item').forEach((element, itemIndex) => {
                element.classList.toggle('active', itemIndex === index);
            });
            currentEmailDetail = {
                id: item.id,
                from: item.from || currentAccount,
                to: item.to || item.to_email || '',
                subject: item.subject || translateAppTextLocal('无主题'),
                body: item.content || '',
                body_type: item.body_type || (item.is_html ? 'html' : 'text'),
                date: item.created_at || '',
                timestamp: item.timestamp || 0,
                attachments: Array.isArray(item.attachments) ? item.attachments : []
            };
            if (typeof showEmailDetailContainer === 'function') {
                showEmailDetailContainer({ source: 'temp' });
            }
            if (typeof setTempDetailFocus === 'function') {
                setTempDetailFocus(true);
            }
            configureTempEmailDetailToolbar('sent');
            if (typeof setEmailDetailToolbarVisibility === 'function') {
                setEmailDetailToolbarVisibility(true, { source: 'temp' });
            }
            renderEmailDetail(currentEmailDetail, { source: 'temp' });
        }

        async function deleteCurrentTempEmailSentMessage() {
            if (tempEmailViewMode !== 'sent' || !currentEmailDetail?.id || !currentAccount) return;
            if (!confirm(translateAppTextLocal('确定要删除这条发件记录吗？'))) return;
            try {
                const response = await fetch(
                    `/api/temp-emails/${encodeURIComponent(currentAccount)}/sent/${encodeURIComponent(currentEmailDetail.id)}`,
                    { method: 'DELETE' }
                );
                const data = await response.json();
                if (!response.ok || !data.success) {
                    handleApiError(data, '删除发件记录失败');
                    return;
                }
                showToast(translateAppTextLocal('发件记录已删除'), 'success');
                currentEmailDetail = null;
                if (typeof setTempDetailFocus === 'function') setTempDetailFocus(false);
                loadTempEmailSentMessages(currentAccount);
            } catch (error) {
                showToast(translateAppTextLocal('删除失败'), 'error');
            }
        }

        async function clearTempEmailSentMessages() {
            if (!currentAccount || tempEmailViewMode !== 'sent') return;
            if (!confirm(`${translateAppTextLocal('确定要清空发件箱吗？')}\n${currentAccount}`)) return;
            try {
                const response = await fetch(`/api/temp-emails/${encodeURIComponent(currentAccount)}/sent`, { method: 'DELETE' });
                const data = await response.json();
                if (!response.ok || !data.success) {
                    handleApiError(data, '清空发件箱失败');
                    return;
                }
                showToast(translateAppTextLocal('发件箱已清空'), 'success');
                currentEmailDetail = null;
                tempEmailSentItems = [];
                if (typeof setTempDetailFocus === 'function') setTempDetailFocus(false);
                loadTempEmailSentMessages(currentAccount);
            } catch (error) {
                showToast(translateAppTextLocal('清空失败'), 'error');
            }
        }

        // 渲染临时邮箱邮件列表到独立页面
        function renderTempEmailMessageList(container, emails) {
            if (!emails || emails.length === 0) {
                container.innerHTML = `<div class="empty-state"><span class="empty-icon">📭</span><p>${translateAppTextLocal('暂无邮件')}</p></div>`;
                return;
            }
            container.innerHTML = emails.map((email, index) => {
                const subject = email.subject || translateAppTextLocal('无主题');
                const from = email.from || translateAppTextLocal('未知发件人');
                const date = email.date || '';
                const preview = (email.body_preview || '').substring(0, 80);
                return `
                    <div class="email-item ${index === 0 ? '' : ''}" onclick="getTempEmailDetail('${escapeJs(email.id || email.message_id || '')}', ${index})">
                        <div class="email-subject">${escapeHtml(subject)}</div>
                        <div class="email-from">${escapeHtml(from)}</div>
                        <div class="email-preview">${escapeHtml(preview)}</div>
                        <div class="email-date">${escapeHtml(date)}</div>
                    </div>
                `;
            }).join('');
        }

        // 获取临时邮件详情
        async function getTempEmailDetail(messageId, index) {
            if (tempEmailViewMode !== 'inbox') return;
            // 开始加载新邮件前清空旧详情并禁用回复按钮，防止加载中或加载失败时误回复上一封邮件
            currentEmailDetail = null;
            document.querySelectorAll('#tempEmailMessageList .email-item').forEach((item, i) => {
                item.classList.toggle('active', i === index);
            });

            if (typeof showEmailDetailContainer === 'function') {
                showEmailDetailContainer({ source: 'temp' });
            }
            if (typeof setTempDetailFocus === 'function') {
                setTempDetailFocus(true);
            }
            if (typeof setEmailDetailToolbarVisibility === 'function') {
                setEmailDetailToolbarVisibility(true, { source: 'temp' });
            }
            configureTempEmailDetailToolbar('inbox');

            const refs = typeof getEmailDetailRefs === 'function'
                ? getEmailDetailRefs({ source: 'temp' })
                : {
                    container: document.getElementById('tempEmailDetail'),
                    toolbar: document.getElementById('tempEmailDetailToolbar')
                };
            const container = refs.container;
            if (container) {
                container.innerHTML = '<div class="loading-overlay"><span class="spinner"></span></div>';
            }

            // BUG-05: stale request guard
            const requestSeq = ++tempEmailDetailRequestSeq;
            const mailboxEmail = String(currentAccount || '').trim();

            try {
                const response = await fetch(`/api/temp-emails/${encodeURIComponent(mailboxEmail)}/messages/${encodeURIComponent(messageId)}`);
                const data = await response.json();

                // 丢弃旧请求：用户已切换到其它邮箱或新详情请求已发起
                if (requestSeq !== tempEmailDetailRequestSeq || String(currentAccount || '').trim() !== mailboxEmail || tempEmailViewMode !== 'inbox') {
                    return;
                }

                if (data.success) {
                    currentEmailDetail = data.email;
                    configureTempEmailDetailToolbar('inbox');
                    renderEmailDetail(data.email, { source: 'temp' });
                } else {
                    handleApiError(data, '加载邮件详情失败');
                    if (container) {
                        container.innerHTML = `
                            <div class="empty-state">
                                <span class="empty-icon">⚠️</span><p>${window.resolveApiErrorMessage ? window.resolveApiErrorMessage(data.error || data, '加载失败', 'Load failed') : (data.error && data.error.message ? data.error.message : '加载失败')}</p>
                            </div>
                        `;
                    }
                }
            } catch (error) {
                if (requestSeq !== tempEmailDetailRequestSeq || String(currentAccount || '').trim() !== mailboxEmail || tempEmailViewMode !== 'inbox') {
                    return;
                }
                if (container) {
                    container.innerHTML = `
                        <div class="empty-state">
                            <span class="empty-icon">⚠️</span><p>网络错误，请重试</p>
                        </div>
                    `;
                }
            }
        }
