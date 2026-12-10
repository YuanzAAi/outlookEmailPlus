from __future__ import annotations

import shutil
import subprocess
import unittest
from pathlib import Path
from unittest.mock import patch

from outlook_web.repositories import temp_emails as temp_emails_repo
from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider
from outlook_web.services.temp_mail_service import TempMailService


class _Provider:
    provider_name = "plugin_demo"
    provider_capabilities = {
        "create_mailbox": True,
        "list_messages": True,
        "get_message_detail": True,
        "delete_mailbox": False,
        "delete_message": True,
        "clear_messages": False,
    }

    def __init__(self, api_base_url: str = "https://mail.example.test") -> None:
        self.api_base_url = api_base_url

    def get_options(self):
        return {
            "provider_name": self.provider_name,
            "api_base_url": self.api_base_url,
            "domains": [{"name": "mail.example.test", "enabled": True}],
        }


class TempMailFrontendContractTest(unittest.TestCase):
    def _get_options(self, provider: _Provider):
        with patch(
            "outlook_web.services.temp_mail_service.get_available_providers",
            return_value=[
                {
                    "name": "cloudflare_temp_mail",
                    "label": "Cloudflare Temp Mail",
                    "version": "1.0.0",
                },
                {
                    "name": "plugin_demo",
                    "label": "Demo Plugin",
                    "version": "0.1.0",
                },
            ],
        ), patch(
            "outlook_web.services.temp_mail_service.settings_repo.get_temp_mail_runtime_provider_name",
            return_value="cloudflare_temp_mail",
        ):
            return TempMailService(provider=provider).get_options(provider_name="plugin_demo")

    def test_options_expose_provider_catalog_status_and_capabilities(self):
        options = self._get_options(_Provider())

        self.assertEqual(options["provider_name"], "plugin_demo")
        self.assertEqual(options["provider_label"], "Demo Plugin")
        self.assertEqual(options["provider_kind"], "plugin")
        self.assertEqual(options["status"], "ready")
        self.assertTrue(options["configured"])
        self.assertFalse(options["capabilities"]["delete_mailbox"])
        self.assertFalse(options["capabilities"]["clear_messages"])
        self.assertEqual(len(options["providers"]), 2)
        self.assertTrue(options["providers"][0]["active"])
        self.assertTrue(options["providers"][1]["selected"])

    def test_options_report_provider_without_base_url_as_not_configured(self):
        options = self._get_options(_Provider(api_base_url=""))

        self.assertTrue(options["enabled"])
        self.assertFalse(options["configured"])
        self.assertEqual(options["status"], "not_configured")

    def test_cloudflare_requires_admin_key_and_enabled_domain(self):
        provider = CloudflareTempMailProvider()
        domains = [{"name": "mail.example.test", "enabled": True}]
        with patch(
            "outlook_web.services.temp_mail_service.settings_repo.get_temp_mail_runtime_provider_name",
            return_value="cloudflare_temp_mail",
        ), patch.object(provider, "_base_url", return_value="https://mail.example.test"), patch.object(
            provider, "_admin_key", return_value=""
        ), patch(
            "outlook_web.services.temp_mail_provider_cf.settings_repo.get_cf_worker_domains",
            return_value=domains,
        ), patch(
            "outlook_web.services.temp_mail_provider_cf.settings_repo.get_cf_worker_default_domain",
            return_value="mail.example.test",
        ), patch(
            "outlook_web.services.temp_mail_provider_cf.settings_repo.get_cf_worker_prefix_rules",
            return_value={},
        ):
            options = TempMailService(provider=provider).get_options()

        self.assertFalse(options["configured"])
        self.assertEqual(options["status"], "not_configured")

    def test_mailbox_public_dto_is_safe_and_uses_native_cloudflare_metadata(self):
        dto = temp_emails_repo.build_temp_mailbox_public_dto(
            {
                "email": "native@example.test",
                "source": temp_emails_repo.DEFAULT_TEMP_MAIL_SOURCE,
                "mailbox_type": "user",
                "visible_in_ui": 1,
                "status": "active",
                "meta_json": '{"provider_jwt":"must-not-leak"}',
            }
        )

        self.assertEqual(dto["provider_name"], temp_emails_repo.DEFAULT_TEMP_MAIL_PROVIDER_NAME)
        self.assertEqual(dto["compatibility_mode"], "native")
        self.assertEqual(dto["read_capability"], temp_emails_repo.TEMP_MAIL_READ_CAPABILITY)
        self.assertIn("clear_messages", dto["provider_capabilities"])
        self.assertNotIn("provider_jwt", str(dto))

    def test_temp_email_compose_and_sent_detail_attachment_contract(self):
        repo_root = Path(__file__).resolve().parents[1]
        temp_js = (repo_root / "static" / "js" / "features" / "temp_emails.js").read_text(encoding="utf-8")
        emails_js = (repo_root / "static" / "js" / "features" / "emails.js").read_text(encoding="utf-8")
        main_css = (repo_root / "static" / "css" / "main.css").read_text(encoding="utf-8")

        for token in (
            'id="tempComposeAttachments"',
            'id="tempComposeAttachBtn"',
            'id="tempComposeAttachmentList"',
            "temp-mail-file-input-hidden",
            "function triggerTempComposeAttachmentPicker(",
            "function handleTempComposeAttachmentSelect(",
            "function removeTempComposeAttachment(",
            "function replyTempEmailMessage(",
            "function parseTempReplyRecipient(",
            "function formatTempReplySubject(",
            "function buildTempReplyHeaders(",
            "function escapeTempHtmlAttr(",
            "function isTempComposeSending(",
            "function readFileAsPureBase64(",
            "TEMP_COMPOSE_MAX_ATTACHMENTS = 5",
            "TEMP_COMPOSE_MAX_SINGLE_BYTES = 10 * 1024 * 1024",
            "TEMP_COMPOSE_MAX_TOTAL_BYTES = 15 * 1024 * 1024",
            "'.ade'",
            "'.exe'",
            "payload.attachments = encodedAttachments;",
            "payload.in_reply_to = replyHeadersSnapshot.in_reply_to;",
            "let tempEmailComposeSeq = 0;",
            "let tempComposeSendingSeq = 0;",
            "const composeSeq = tempEmailComposeSeq;",
            "const isSameComposeSession = () => (",
        ):
            self.assertIn(token, temp_js)

        # 验证发件邮箱与写信代际计数在读取附件前捕获，避免切换邮箱导致错发或误清
        fn_start = temp_js.index("async function sendTempEmailMessage(event)")
        fn_end = temp_js.index("// 清空临时邮箱的所有邮件", fn_start)
        fn_body = temp_js[fn_start:fn_end]
        self.assertLess(
            fn_body.index("const mailboxEmail = String(currentAccount || '').trim();"),
            fn_body.index("await readFileAsPureBase64(file)"),
        )
        self.assertLess(
            fn_body.index("const composeSeq = tempEmailComposeSeq;"),
            fn_body.index("await readFileAsPureBase64(file)"),
        )
        self.assertIn("if (isSameComposeSession()) {", fn_body)
        self.assertIn("if (sendButton && document.body.contains(sendButton))", fn_body)

        self.assertIn("email-detail-attachment-chip", emails_js)
        self.assertIn(".temp-mail-attachment-chip", main_css)
        self.assertIn(".email-detail-attachment-chip", main_css)

    def test_send_temp_email_message_captures_sender_and_guards_ui_across_mailbox_switch(self):
        if shutil.which("node") is None:
            self.skipTest("node is not installed")

        repo_root = Path(__file__).resolve().parents[1]
        temp_js_path = repo_root / "static" / "js" / "features" / "temp_emails.js"

        node_script = r"""
const fs = require('fs');
const vm = require('vm');

const filePath = process.argv[2] || process.argv[1];
const code = fs.readFileSync(filePath, 'utf8');

function createHarness(options = {}) {
  const sendButton = { disabled: false, textContent: '发送' };
  let pickerClickCount = 0;
  const attachmentInput = { disabled: false, value: '', click() { pickerClickCount += 1; } };
  const attachButton = { disabled: false, textContent: '📎 添加附件' };
  const attachmentList = { innerHTML: '', style: {} };
  const makeClassList = (initial = []) => {
    const classes = new Set(initial);
    return {
      contains: (name) => classes.has(name),
      toggle: (name, force) => {
        const shouldAdd = force === undefined ? !classes.has(name) : Boolean(force);
        if (shouldAdd) classes.add(name);
        else classes.delete(name);
        return shouldAdd;
      },
    };
  };
  const elements = {
    'page-temp-emails': { classList: makeClassList(options.onTempPage ? [] : ['page-hidden']) },
    tempComposeSendBtn: sendButton,
    tempComposeAttachments: attachmentInput,
    tempComposeAttachBtn: attachButton,
    tempComposeAttachmentList: attachmentList,
    tempComposeFromName: { value: 'Origin' },
    tempComposeTo: { value: 'probe@yuangod.cc.cd', focus() {} },
    tempComposeToName: { value: 'Probe' },
    tempComposeSubject: { value: 'Race test' },
    tempComposeContent: { value: 'Body', focus() {}, setSelectionRange() {} },
    tempComposeFormat: { value: 'text', disabled: false },
    accountList: { innerHTML: 'NORMAL_ACCOUNTS' },
    tempEmailContainer: { innerHTML: '' },
    tempEmailDetail: { innerHTML: '' },
    tempEmailDetailTitle: { textContent: '' },
    tempEmailDetailBackBtn: { style: {} },
    tempEmailFullscreenBtn: { style: {} },
    tempEmailVerificationBtn: { style: {} },
    tempEmailTrustLabel: { style: {} },
    tempEmailReplyBtn: { style: { display: 'none' } },
    tempEmailInboxDeleteBtn: { style: {} },
    tempEmailSentDeleteBtn: { style: { display: 'none' } },
    tempEmailMessageList: { innerHTML: '' },
    tempEmailCurrentName: { textContent: '' },
    tempEmailViewActions: { style: {} },
    tempEmailViewTabs: { classList: makeClassList(['single-tab']) },
    tempEmailInboxTab: { classList: makeClassList(['active']) },
    tempEmailSentTab: { classList: makeClassList(), disabled: false, style: { display: 'none' } },
    tempEmailComposeBtn: { disabled: false, style: {} },
    tempEmailRefreshBtn: { style: {}, disabled: false, textContent: '↻', title: '' },
    tempEmailClearSentBtn: { style: {} },
  };
  const fetchCalls = [];
  const toasts = [];
  const apiErrors = [];
  const viewSwitchCalls = [];
  let pendingReadResolve = null;

  // 精确模拟 main.js 的 escapeHtml（textContent -> innerHTML 不转义双引号）
  const simulateMainEscapeHtml = (text) => String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

  const context = {
    console,
    encodeURIComponent,
    Map,
    Set,
    Array,
    Object,
    String,
    Number,
    Boolean,
    Error,
    Promise,
    currentAccount: 'alpha@yuangod.cc.cd',
    isTempEmailGroup: true,
    currentEmailDetail: null,
    isTrustedMode: false,
    accountsCache: {
      temp: [
        { email: 'alpha@yuangod.cc.cd', capabilities: { send_message: true, list_sent_messages: true } },
        { email: 'beta@2001928.xyz', capabilities: { send_message: true, list_sent_messages: true } },
        { email: 'recv@chosen1.cc.cd', capabilities: { send_message: false, list_sent_messages: true } },
      ],
    },
    groups: [],
    document: {
      body: { contains: (node) => node === elements.tempComposeSendBtn },
      getElementById: (id) => elements[id] || null,
      querySelectorAll: () => [],
    },
    window: {},
    translateAppTextLocal: (text) => text,
    escapeHtml: simulateMainEscapeHtml,
    escapeJs: (text) => String(text || ''),
    getUiLanguage: () => 'zh',
    showToast: (msg, type) => toasts.push({ msg, type }),
    handleApiError: (data, fallback) => {
      apiErrors.push({ data, fallback });
      toasts.push({ msg: fallback, type: 'error', data });
    },
    stopAllPolls: () => {},
    resetEmailDetailState: () => {},
    setTempDetailFocus: () => {},
    hideEmailDetailContainer: () => {},
    showEmailDetailContainer: () => {},
    setEmailDetailToolbarVisibility: () => {},
    fetch: async (url, init) => {
      fetchCalls.push({ url, init });
      if (typeof options.fetchImpl === 'function') {
        return options.fetchImpl(url, init);
      }
      return {
        ok: true,
        status: 200,
        json: async () => ({ success: true, data: { status: 'ok' } }),
      };
    },
  };

  vm.createContext(context);
  vm.runInContext(code, context, { filename: filePath });

  // 用可控的异步附件读取覆盖 FileReader 包装，便于在 await 期间精准切换邮箱
  vm.runInContext(`
    readFileAsPureBase64 = () => new Promise((resolve) => {
      __setPendingReadResolve(resolve);
    });
    const __origSwitchTempEmailView = switchTempEmailView;
    switchTempEmailView = (mode) => {
      __recordViewSwitch(mode);
      return __origSwitchTempEmailView(mode);
    };
    loadTempEmailMessages = async () => {};
    loadTempEmailSentMessages = async () => {};
    this.__getState = () => ({
      currentAccount,
      tempEmailViewMode,
      tempEmailComposeSeq,
      sending: isTempComposeSending(),
      attachmentNames: tempComposeAttachments.map((f) => f.name),
    });
    this.__setAttachments = (files) => { tempComposeAttachments = files; renderTempComposeAttachmentList(); };
    this.__selectFiles = (files) => handleTempComposeAttachmentSelect({ target: { files, value: 'picked' } });
    this.__triggerAttachPicker = () => triggerTempComposeAttachmentPicker();
    this.__removeAttachment = (idx) => removeTempComposeAttachment(idx);
    this.__renderAttachments = () => renderTempComposeAttachmentList();
    this.__openCompose = () => openTempEmailCompose();
    this.__replyCurrent = () => replyTempEmailMessage();
    this.__parseReplyRecipient = (detail) => parseTempReplyRecipient(detail);
    this.__buildReplyHeaders = (detail) => buildTempReplyHeaders(detail);
    this.__refreshCacheOnly = () => refreshTempEmailsCacheOnly();
    this.__getTempDetail = (id, idx) => getTempEmailDetail(id, idx);
    this.__setCurrentEmailDetail = (detail) => { currentEmailDetail = detail; };
    this.__setIsTempGroup = (val) => { isTempEmailGroup = val; };
    this.__configureToolbar = (mode) => configureTempEmailDetailToolbar(mode);
    this.__selectTempEmail = (email) => selectTempEmail(email);
    this.__switchView = (mode) => switchTempEmailView(mode);
    this.__updateViewControls = () => updateTempEmailViewControls();
    this.__send = () => sendTempEmailMessage({ preventDefault() {} });
    this.__replaceSendButton = (btn) => { __setSendButton(btn); };
  `, Object.assign(context, {
    __setPendingReadResolve: (fn) => { pendingReadResolve = fn; },
    __recordViewSwitch: (mode) => viewSwitchCalls.push(mode),
    __setSendButton: (btn) => { elements.tempComposeSendBtn = btn; },
  }));

  return {
    context,
    fetchCalls,
    toasts,
    apiErrors,
    viewSwitchCalls,
    sendButton,
    attachButton,
    getPickerClickCount: () => pickerClickCount,
    attachmentInput,
    attachmentList,
    elements,
    resolveRead: (b64) => {
      if (!pendingReadResolve) throw new Error('readFileAsPureBase64 was not awaited');
      const fn = pendingReadResolve;
      pendingReadResolve = null;
      fn(b64);
    },
  };
}

(async () => {
  // 场景 1：渲染含双引号的文件名时 title 必须转义双引号，杜绝属性逃逸 XSS
  const h0 = createHarness();
  h0.context.__openCompose();
  h0.context.__setAttachments([{ name: 'x" onmouseover="alert(1)" a=".txt', size: 16, type: 'text/plain' }]);
  const renderedHtml = h0.attachmentList.innerHTML;
  const openTagMatch = renderedHtml.match(/<span class="temp-mail-attachment-name"[^>]*>/);
  if (!openTagMatch) {
    throw new Error(`attachment name span not found: ${renderedHtml}`);
  }
  const openTag = openTagMatch[0];
  if (openTag !== '<span class="temp-mail-attachment-name" title="x&quot; onmouseover=&quot;alert(1)&quot; a=&quot;.txt">') {
    throw new Error(`title attribute was not safely escaped: ${openTag}`);
  }
  if (openTag.includes('onmouseover="alert(1)"')) {
    throw new Error(`unescaped attribute breakout found in tag: ${openTag}`);
  }

  // 场景 2：发送期间锁定附件增删；读取附件期间切换到另一邮箱并开启新草稿，旧成功提示带原发件邮箱且不污染新草稿
  const h1 = createHarness();
  h1.context.__openCompose();
  h1.context.__setAttachments([{ name: 'origin.txt', size: 10, type: 'text/plain' }]);

  const sendPromise = h1.context.__send();
  await Promise.resolve();

  // 发送中时，当前草稿的附件输入框与移除按钮均被锁定，增删操作应被忽略
  if (!h1.attachmentInput.disabled) {
    throw new Error('attachment file input should be disabled while sending');
  }
  if (!h1.attachmentList.innerHTML.includes(' disabled>×')) {
    throw new Error(`remove button should be disabled while sending: ${h1.attachmentList.innerHTML}`);
  }
  h1.context.__removeAttachment(0);
  h1.context.__selectFiles([{ name: 'blocked-during-send.txt', size: 12, type: 'text/plain' }]);
  if (JSON.stringify(h1.context.__getState().attachmentNames) !== JSON.stringify(['origin.txt'])) {
    throw new Error(`attachments mutated while sending: ${JSON.stringify(h1.context.__getState().attachmentNames)}`);
  }

  // 切换到 beta 邮箱并新建草稿、添加新附件（新会话不受旧请求锁定）
  h1.context.__selectTempEmail('beta@2001928.xyz');
  h1.context.__openCompose();
  const newBtn = { disabled: false, textContent: '发送' };
  h1.context.__replaceSendButton(newBtn);
  h1.attachmentInput.disabled = false;
  h1.context.__selectFiles([{ name: 'new-draft.txt', size: 12, type: 'text/plain' }]);

  h1.resolveRead('aGVsbG8=');
  await sendPromise;

  if (h1.fetchCalls.length !== 1) {
    throw new Error(`expected 1 fetch call, got ${h1.fetchCalls.length}`);
  }
  if (h1.fetchCalls[0].url !== '/api/temp-emails/alpha%40yuangod.cc.cd/send') {
    throw new Error(`sent with wrong sender URL: ${h1.fetchCalls[0].url}`);
  }
  const s1 = h1.context.__getState();
  if (s1.currentAccount !== 'beta@2001928.xyz') {
    throw new Error(`unexpected currentAccount: ${s1.currentAccount}`);
  }
  if (s1.tempEmailViewMode !== 'compose') {
    throw new Error(`new compose view was overwritten: ${s1.tempEmailViewMode}`);
  }
  if (JSON.stringify(s1.attachmentNames) !== JSON.stringify(['new-draft.txt'])) {
    throw new Error(`new draft attachments were clobbered: ${JSON.stringify(s1.attachmentNames)}`);
  }
  if (h1.viewSwitchCalls.length !== 0) {
    throw new Error(`switchTempEmailView should not have been called: ${JSON.stringify(h1.viewSwitchCalls)}`);
  }
  if (h1.toasts.length !== 1 || h1.toasts[0].msg !== 'alpha@yuangod.cc.cd: 邮件已发送') {
    throw new Error(`background success toast must identify sender mailbox: ${JSON.stringify(h1.toasts)}`);
  }

  // 场景 3：切走后后台发信失败，不调用 handleApiError，且错误提示标明原发件邮箱
  const hErrBg = createHarness({
    fetchImpl: async () => ({
      ok: false,
      status: 502,
      json: async () => ({ success: false, error: { message: '上游拒绝' } }),
    }),
  });
  hErrBg.context.__openCompose();
  hErrBg.context.__setAttachments([{ name: 'fail.txt', size: 8, type: 'text/plain' }]);
  const pErrBg = hErrBg.context.__send();
  await Promise.resolve();
  hErrBg.context.__selectTempEmail('beta@2001928.xyz');
  hErrBg.resolveRead('ZmFpbA==');
  await pErrBg;
  if (hErrBg.apiErrors.length !== 0) {
    throw new Error(`handleApiError should not be called after switching mailbox: ${JSON.stringify(hErrBg.apiErrors)}`);
  }
  if (hErrBg.toasts.length !== 1 || hErrBg.toasts[0].msg !== 'alpha@yuangod.cc.cd: 上游拒绝') {
    throw new Error(`background failure toast must identify sender mailbox: ${JSON.stringify(hErrBg.toasts)}`);
  }

  // 场景 4：同会话发送失败时，finally 应解锁按钮与附件增删控件
  const hErrSame = createHarness({
    fetchImpl: async () => ({
      ok: false,
      status: 500,
      json: async () => ({ success: false, error: { message: '临时故障' } }),
    }),
  });
  hErrSame.context.__openCompose();
  hErrSame.context.__setAttachments([{ name: 'retry.txt', size: 8, type: 'text/plain' }]);
  const pErrSame = hErrSame.context.__send();
  await Promise.resolve();
  hErrSame.resolveRead('cmV0cnk=');
  await pErrSame;
  if (hErrSame.sendButton.disabled || hErrSame.attachmentInput.disabled) {
    throw new Error('controls should be re-enabled after same-session send failure');
  }
  hErrSame.context.__removeAttachment(0);
  if (hErrSame.context.__getState().attachmentNames.length !== 0) {
    throw new Error('attachment remove should work again after failure unlock');
  }

  // 场景 5：同一写信会话正常完成时应清空附件并切换到 sent 视图
  const h2 = createHarness();
  h2.context.__openCompose();
  h2.context.__setAttachments([{ name: 'ok.txt', size: 5, type: 'text/plain' }]);
  const p2 = h2.context.__send();
  await Promise.resolve();
  h2.resolveRead('aGVsbG8=');
  await p2;

  const s2 = h2.context.__getState();
  if (h2.fetchCalls[0].url !== '/api/temp-emails/alpha%40yuangod.cc.cd/send') {
    throw new Error(`unexpected normal URL: ${h2.fetchCalls[0].url}`);
  }
  if (s2.attachmentNames.length !== 0) {
    throw new Error(`attachments should be cleared on same session: ${JSON.stringify(s2.attachmentNames)}`);
  }
  if (s2.tempEmailViewMode !== 'sent' || h2.viewSwitchCalls[0] !== 'sent') {
    throw new Error(`expected switch to sent view, got ${s2.tempEmailViewMode}`);
  }
  if (h2.toasts.length !== 1 || h2.toasts[0].msg !== '邮件已发送') {
    throw new Error(`same-session success toast mismatch: ${JSON.stringify(h2.toasts)}`);
  }

  // 场景 6：写信按钮与已发送 Tab 随当前邮箱发信能力动态显隐与单列收敛（含撤销发信能力回退收件箱）
  const hVis = createHarness({
    onTempPage: true,
    fetchImpl: async (url) => {
      if (url === '/api/temp-emails') {
        return {
          ok: true,
          status: 200,
          json: async () => ({
            success: true,
            emails: [
              { email: 'alpha@yuangod.cc.cd', capabilities: { send_message: false, list_sent_messages: true, clear_sent_messages: true } },
              { email: 'beta@2001928.xyz', capabilities: { send_message: true, list_sent_messages: false } },
              { email: 'recv@chosen1.cc.cd', capabilities: { send_message: false, list_sent_messages: true } },
            ],
          }),
        };
      }
      return { ok: true, status: 200, json: async () => ({ success: true, data: { status: 'ok' } }) };
    },
  });
  hVis.context.__selectTempEmail('recv@chosen1.cc.cd');
  if (hVis.elements.tempEmailComposeBtn.style.display !== 'none' || !hVis.elements.tempEmailComposeBtn.disabled) {
    throw new Error(`compose button should be hidden for receive-only mailbox: ${JSON.stringify(hVis.elements.tempEmailComposeBtn)}`);
  }
  if (
    hVis.elements.tempEmailSentTab.style.display !== 'none'
    || !hVis.elements.tempEmailSentTab.disabled
    || !hVis.elements.tempEmailViewTabs.classList.contains('single-tab')
  ) {
    throw new Error('sent tab should be hidden and viewTabs single-tab for receive-only mailbox');
  }
  hVis.context.__switchView('sent');
  if (hVis.context.__getState().tempEmailViewMode !== 'inbox') {
    throw new Error('receive-only mailbox must stay in inbox when switching to sent');
  }
  hVis.context.__selectTempEmail('alpha@yuangod.cc.cd');
  if (hVis.elements.tempEmailComposeBtn.style.display !== '' || hVis.elements.tempEmailComposeBtn.disabled) {
    throw new Error(`compose button should be visible for send-capable mailbox: ${JSON.stringify(hVis.elements.tempEmailComposeBtn)}`);
  }
  if (
    hVis.elements.tempEmailSentTab.style.display !== ''
    || hVis.elements.tempEmailSentTab.disabled
    || hVis.elements.tempEmailViewTabs.classList.contains('single-tab')
  ) {
    throw new Error('sent tab should be visible and two-column for send-capable mailbox');
  }
  hVis.context.__switchView('sent');
  if (hVis.context.__getState().tempEmailViewMode !== 'sent') {
    throw new Error('send-capable mailbox should enter sent view');
  }
  // 模拟在已发送视图期间，同步域名后发信能力被撤销，应自动回退收件箱并隐藏已发送 Tab 与清空按钮
  await hVis.context.__refreshCacheOnly();
  if (
    hVis.context.__getState().tempEmailViewMode !== 'inbox'
    || hVis.elements.tempEmailSentTab.style.display !== 'none'
    || !hVis.elements.tempEmailViewTabs.classList.contains('single-tab')
    || hVis.elements.tempEmailClearSentBtn.style.display !== 'none'
  ) {
    throw new Error('revoking send capability while on sent view must fall back to inbox and hide sent controls');
  }
  // send_message=true 但 list_sent_messages=false 时仅显示写信，不显示已发送 Tab，发送后回退 inbox
  hVis.context.__selectTempEmail('beta@2001928.xyz');
  if (
    hVis.elements.tempEmailComposeBtn.style.display !== ''
    || hVis.elements.tempEmailSentTab.style.display !== 'none'
    || !hVis.elements.tempEmailViewTabs.classList.contains('single-tab')
  ) {
    throw new Error('send-only mailbox without list_sent_messages must hide sent tab while keeping compose button');
  }
  hVis.context.__openCompose();
  await hVis.context.__send();
  if (hVis.context.__getState().tempEmailViewMode !== 'inbox') {
    throw new Error('send-only mailbox without sentbox should fall back to inbox after sending');
  }
  hVis.context.__selectTempEmail('recv@chosen1.cc.cd');
  hVis.context.accountsCache.temp[2].capabilities.send_message = true;
  hVis.context.__updateViewControls();
  if (
    hVis.elements.tempEmailComposeBtn.style.display !== ''
    || hVis.elements.tempEmailComposeBtn.disabled
    || hVis.elements.tempEmailSentTab.style.display !== ''
    || hVis.elements.tempEmailViewTabs.classList.contains('single-tab')
  ) {
    throw new Error(`compose & sent tab should dynamically appear once domain gains send capability`);
  }

  // 场景 7：回复按钮动态显隐 + 回复自动预填与标准 In-Reply-To / References 透传 + 美化附件按钮联动
  const hReply = createHarness();
  hReply.context.__selectTempEmail('recv@chosen1.cc.cd');
  hReply.context.__configureToolbar('inbox');
  if (hReply.elements.tempEmailReplyBtn.style.display !== 'none') {
    throw new Error('reply button must be hidden for receive-only mailbox');
  }
  hReply.context.__selectTempEmail('alpha@yuangod.cc.cd');
  hReply.context.__configureToolbar('inbox');
  if (hReply.elements.tempEmailReplyBtn.style.display !== '') {
    throw new Error('reply button must be visible on inbox detail for send-capable mailbox');
  }
  hReply.context.__configureToolbar('sent');
  if (hReply.elements.tempEmailReplyBtn.style.display !== 'none') {
    throw new Error('reply button must be hidden on sent detail');
  }
  hReply.context.__configureToolbar('inbox');
  hReply.context.__setCurrentEmailDetail({
    id: 'cf_1519',
    from: 'SheerID <noreply@sheerid.com>',
    reply_to: 'SheerID Support <verification-help@sheerid.com>',
    subject: '[SheerID] Manual Verification',
    body: '<p>Please upload your <b>student ID</b>.</p>',
    body_type: 'html',
    text_content: 'Please upload your student ID.',
    date: '2026-12-10T01:00:00Z',
    rfc_message_id: '<msg-1519@sheerid.com>',
    references: '<root-1000@sheerid.com>',
  });
  hReply.context.__replyCurrent();
  if (hReply.elements.tempComposeTo.value !== 'verification-help@sheerid.com') {
    throw new Error(`unexpected reply recipient: ${hReply.elements.tempComposeTo.value}`);
  }
  if (hReply.elements.tempComposeToName.value !== 'SheerID Support') {
    throw new Error(`unexpected reply recipient name: ${hReply.elements.tempComposeToName.value}`);
  }
  if (hReply.elements.tempComposeSubject.value !== 'Re: [SheerID] Manual Verification') {
    throw new Error(`unexpected reply subject: ${hReply.elements.tempComposeSubject.value}`);
  }
  if (!hReply.elements.tempComposeContent.value.includes('> Please upload your student ID.')) {
    throw new Error(`quoted body missing: ${hReply.elements.tempComposeContent.value}`);
  }
  // 附件触发按钮联动 hidden file input 且满 5 个后禁用
  hReply.context.__triggerAttachPicker();
  if (hReply.getPickerClickCount() !== 1) {
    throw new Error(`expected picker click count 1, got ${hReply.getPickerClickCount()}`);
  }
  hReply.context.__selectFiles([
    { name: 'doc.pdf', size: 100, type: 'application/pdf' },
  ]);
  if (hReply.attachButton.disabled) {
    throw new Error('attach button should stay enabled with 1/5 attachments');
  }
  const pReply = hReply.context.__send();
  await Promise.resolve();
  if (!hReply.attachButton.disabled) {
    throw new Error('attach button must be disabled while sending');
  }
  hReply.resolveRead('JVBERi0x');
  await pReply;
  const sentBody = JSON.parse(hReply.fetchCalls[0].init.body);
  if (sentBody.in_reply_to !== '<msg-1519@sheerid.com>') {
    throw new Error(`missing in_reply_to in reply send payload: ${JSON.stringify(sentBody)}`);
  }
  if (sentBody.references !== '<root-1000@sheerid.com> <msg-1519@sheerid.com>') {
    throw new Error(`unexpected references in reply send payload: ${JSON.stringify(sentBody)}`);
  }
  if (!Array.isArray(sentBody.attachments) || sentBody.attachments[0].filename !== 'doc.pdf') {
    throw new Error(`reply attachment missing: ${JSON.stringify(sentBody)}`);
  }
  if (sentBody.is_html !== false || !hReply.elements.tempComposeFormat.disabled) {
    throw new Error(`reply draft must stay locked to plain text: is_html=${sentBody.is_html}, disabled=${hReply.elements.tempComposeFormat.disabled}`);
  }

  // 场景 8：嵌套 RFC 5322 注释、域字面量含 > 的 References 与后端明确 reply_to_email 优先级
  const parsedComment = hReply.context.__parseReplyRecipient({
    reply_to: '( old@example.org ) sender@example.com',
  });
  if (parsedComment.email !== 'sender@example.com') {
    throw new Error(`comment hijacked reply recipient: ${JSON.stringify(parsedComment)}`);
  }
  const parsedNestedComment = hReply.context.__parseReplyRecipient({
    reply_to: 'sender@example.com (outer (inner) <wrong@example.com>)',
  });
  if (parsedNestedComment.email !== 'sender@example.com') {
    throw new Error(`nested comment hijacked reply recipient: ${JSON.stringify(parsedNestedComment)}`);
  }
  const literalHeaders = hReply.context.__buildReplyHeaders({
    rfc_message_id: '<cur@[a>b]>',
    references: '<root@[host>name]><mid@example.com>',
  });
  if (!literalHeaders || literalHeaders.references !== '<root@[host>name]> <mid@example.com> <cur@[a>b]>') {
    throw new Error(`domain-literal references lost token: ${JSON.stringify(literalHeaders)}`);
  }
  const parsedExplicit = hReply.context.__parseReplyRecipient({
    reply_to_email: 'right@example.com',
    reply_to_name: 'Support <wrong@example.com>',
    reply_to: 'Support <wrong@example.com> <right@example.com>',
  });
  if (parsedExplicit.email !== 'right@example.com' || parsedExplicit.name !== 'Support <wrong@example.com>') {
    throw new Error(`explicit reply_to_email ignored: ${JSON.stringify(parsedExplicit)}`);
  }

  // 场景 9：即便 isTempEmailGroup 仍为 true，只要不在临时邮箱页面，refreshTempEmailsCacheOnly 也不得覆盖 #accountList
  const hCache = createHarness({
    fetchImpl: async () => ({
      ok: true,
      status: 200,
      json: async () => ({
        success: true,
        emails: [{ email: 'alpha@yuangod.cc.cd', capabilities: { send_message: true } }],
      }),
    }),
  });
  hCache.context.__setIsTempGroup(true);
  await hCache.context.__refreshCacheOnly();
  if (hCache.elements.accountList.innerHTML !== 'NORMAL_ACCOUNTS') {
    throw new Error(`refreshTempEmailsCacheOnly clobbered #accountList: ${hCache.elements.accountList.innerHTML}`);
  }

  // 场景 10：开始加载新邮件详情时立即清空 currentEmailDetail 并禁用回复按钮
  let resolveDetailFetch = null;
  const hDet = createHarness({
    fetchImpl: () => new Promise((resolve) => {
      resolveDetailFetch = () => resolve({
        ok: true,
        status: 200,
        json: async () => ({ success: true, email: { id: 'cf_2', from: 'b@example.com', subject: 'Second' } }),
      });
    }),
  });
  hDet.context.__selectTempEmail('alpha@yuangod.cc.cd');
  hDet.context.__setCurrentEmailDetail({ id: 'cf_1', from: 'a@example.com', subject: 'First' });
  hDet.context.__configureToolbar('inbox');
  const detailPromise = hDet.context.__getTempDetail('cf_2', 1);
  if (!hDet.elements.tempEmailReplyBtn.disabled) {
    throw new Error('reply button must be disabled while loading new email detail');
  }
  hDet.context.renderEmailDetail = () => {};
  resolveDetailFetch();
  await detailPromise;
  if (hDet.elements.tempEmailReplyBtn.disabled) {
    throw new Error('reply button should be enabled after new email detail loads');
  }

  process.stdout.write('OK');
})().catch((err) => {
  console.error(err);
  process.exit(1);
});
"""

        result = subprocess.run(
            ["node", "-e", node_script, "--", str(temp_js_path)],
            capture_output=True,
            text=True,
            check=False,
        )

        self.assertEqual(
            result.returncode,
            0,
            msg=f"node stdout:\n{result.stdout}\nnode stderr:\n{result.stderr}",
        )

    def test_temp_email_list_domain_filter_starred_view_and_fullscreen_scroll(self):
        repo_root = Path(__file__).resolve().parents[1]
        index_html = (repo_root / "templates" / "index.html").read_text(encoding="utf-8")
        main_css = (repo_root / "static" / "css" / "main.css").read_text(encoding="utf-8")
        self.assertIn('<option value="__starred__">⭐ 收藏</option>', index_html)
        self.assertIn('id="tempEmailDomainFilterSelect"', index_html)
        # 通用 .show { display:block !important } 会覆盖全屏模态框的 flex 布局，必须以 !important 覆盖回 flex
        self.assertIn(".fullscreen-email-modal.show { display: flex !important; }", main_css)

        if shutil.which("node") is None:
            self.skipTest("node is not installed")

        temp_js_path = repo_root / "static" / "js" / "features" / "temp_emails.js"
        node_script = r"""
const fs = require('fs');
const vm = require('vm');
const filePath = process.argv[2] || process.argv[1];
const code = fs.readFileSync(filePath, 'utf8');

const style = () => ({ display: '' });
let tempPageHidden = false;
const elements = {
  'page-temp-emails': { classList: { contains: (name) => name === 'page-hidden' && tempPageHidden } },
  accountList: { innerHTML: '' },
  tempEmailContainer: { innerHTML: '' },
  tempEmailProviderSelect: { value: 'cloudflare_temp_mail', options: [], dataset: {} },
  tempEmailDomainFilterSelect: { innerHTML: '', value: '', dataset: {} },
  tempEmailPrefixInput: { disabled: false, style: style() },
  tempEmailDomainSelect: { disabled: false, innerHTML: '', value: '', style: style() },
  tempEmailOptionsHint: { textContent: '', style: style() },
  tempEmailOptionsStatus: { textContent: '', style: { display: 'none' } },
};
const fetchCalls = [];
const toasts = [];
const context = {
  console, encodeURIComponent, Map, Set, Array, Object, String, Number, Boolean, Error, Promise, JSON,
  currentAccount: null,
  isTempEmailGroup: true,
  accountsCache: {
    temp: [
      { email: 'alpha@yuangod.cc.cd', domain: 'yuangod.cc.cd', starred: true, tags: [{ id: 7, name: 'old' }] },
      { email: 'beta@arthur6.com', starred: false, tags: [] },
      { email: 'gamma@yuangod.cc.cd', domain: 'yuangod.cc.cd', tags: [] },
      { email: 'stu@edu.example', edu_mail: true, backing_email: 'relay@yuangod.cc.cd', starred: true },
    ],
  },
  groups: [],
  document: {
    body: { contains: () => true },
    getElementById: (id) => elements[id] || null,
    querySelectorAll: () => [],
  },
  window: {},
  translateAppTextLocal: (text) => text,
  escapeHtml: (text) => String(text || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'),
  escapeJs: (text) => String(text || ''),
  getUiLanguage: () => 'zh',
  showToast: (msg, type) => toasts.push({ msg, type }),
  handleApiError: () => {},
  fetch: async (url, init) => {
    fetchCalls.push({ url, init });
    if (String(url).includes('/organization')) {
      const body = JSON.parse(init.body);
      return { ok: true, status: 200, json: async () => ({ success: true, mailbox: { starred: body.starred } }) };
    }
    return { ok: true, status: 200, json: async () => ({ success: true, options: { domains: [] } }) };
  },
};
vm.createContext(context);
vm.runInContext(code, context, { filename: filePath });
const run = (expr) => vm.runInContext(expr, context);
const cards = () => (elements.tempEmailContainer.innerHTML.match(/class="account-card /g) || []).length;
const assert = (cond, msg) => { if (!cond) throw new Error(`${msg}\n${elements.tempEmailContainer.innerHTML}`); };

(async () => {
  // 场景 1：CF 视图展示非教育邮箱、域名筛选带计数、卡片带星标且不再出现标签入口
  run("renderTempEmailList(accountsCache.temp)");
  assert(cards() === 3, 'cloudflare view should list 3 non-edu mailboxes');
  const filterHtml = elements.tempEmailDomainFilterSelect.innerHTML;
  assert(filterHtml.includes('全部域名 (3)') && filterHtml.includes('yuangod.cc.cd (2)') && filterHtml.includes('arthur6.com (1)'),
    `unexpected domain filter options: ${filterHtml}`);
  const html = elements.tempEmailContainer.innerHTML;
  assert(!html.includes('🏷') && !html.includes('TempEmailTag') && !html.includes('tag-badge'), 'tag UI must be removed');
  assert((html.match(/temp-email-star-btn is-starred/g) || []).length === 1, 'exactly one starred card expected');
  assert((html.match(/>☆<\/button>/g) || []).length === 2, 'two unstarred cards expected');

  // 场景 2：按域名筛选
  run("filterTempEmailsByDomain('arthur6.com')");
  assert(cards() === 1 && elements.tempEmailContainer.innerHTML.includes('beta@arthur6.com'), 'domain filter should keep only arthur6.com');
  assert(elements.tempEmailDomainFilterSelect.value === 'arthur6.com', 'domain filter select should reflect selection');

  // 场景 3：切到收藏视图：隐藏创建控件，仅显示已收藏的非教育邮箱；失效的域名筛选回落为全部
  elements.tempEmailProviderSelect.value = '__starred__';
  run("onTempEmailProviderChange('__starred__')");
  assert(elements.tempEmailPrefixInput.style.display === 'none' && elements.tempEmailDomainSelect.style.display === 'none'
    && elements.tempEmailOptionsHint.style.display === 'none', 'creation controls must be hidden in starred view');
  assert(elements.tempEmailPrefixInput.disabled === true, 'prefix input must be disabled in starred view');
  assert(elements.tempEmailProviderSelect.dataset.provider === '__starred__', 'select data-provider should follow the selected option');
  assert(cards() === 1 && elements.tempEmailContainer.innerHTML.includes('alpha@yuangod.cc.cd'), 'starred view should list only starred mailbox');
  assert(!elements.tempEmailContainer.innerHTML.includes('stu@edu.example'), 'edu mailbox must not appear in starred view');
  assert(elements.tempEmailDomainFilterSelect.value === '', 'stale domain filter should reset in starred view');
  assert(!fetchCalls.some(call => String(call.url).includes('__starred__')), 'starred view must not request provider options');

  // 场景 4：收藏视图不可创建
  await run("generateTempEmail()");
  assert(toasts.some(t => t.type === 'warning'), 'generate should warn in starred view');
  assert(!fetchCalls.some(call => String(call.url).includes('/generate')), 'generate must not call API in starred view');

  // 场景 5：取消收藏只提交 starred 字段；收藏视图为空并给出引导
  await run("toggleTempEmailStar('alpha@yuangod.cc.cd')");
  const unstarBody = JSON.parse(fetchCalls.filter(call => String(call.url).includes('/organization')).pop().init.body);
  assert(JSON.stringify(unstarBody) === '{"starred":false}', `star toggle must only send starred: ${JSON.stringify(unstarBody)}`);
  assert(cards() === 0 && elements.tempEmailContainer.innerHTML.includes('暂无收藏的邮箱'), 'starred view should show empty state');
  assert(!elements.tempEmailContainer.innerHTML.includes('创建第一个临时邮箱'), 'starred empty state must not offer creation');

  // 场景 6：回到 CF 视图收藏后星标填充，创建控件恢复
  elements.tempEmailProviderSelect.value = 'cloudflare_temp_mail';
  run("onTempEmailProviderChange('cloudflare_temp_mail')");
  assert(elements.tempEmailPrefixInput.style.display === '' && elements.tempEmailPrefixInput.disabled === false, 'creation controls must be restored');
  assert(elements.tempEmailProviderSelect.dataset.provider === 'cloudflare_temp_mail', 'select data-provider should return to cloudflare');
  await run("toggleTempEmailStar('gamma@yuangod.cc.cd')");
  assert(run("findTempMailbox('gamma@yuangod.cc.cd').starred") === true, 'cache should record starred state');
  assert(cards() === 3 && (elements.tempEmailContainer.innerHTML.match(/is-starred/g) || []).length === 1, 'cloudflare view keeps all cards with filled star');

  // 场景 7：收藏请求返回前已离开临时邮箱页且当前为普通分组时，只更新缓存不重绘共享 #accountList
  tempPageHidden = true;
  elements.accountList.innerHTML = 'NORMAL_ACCOUNTS';
  await run("toggleTempEmailStar('beta@arthur6.com')");
  assert(elements.accountList.innerHTML === 'NORMAL_ACCOUNTS', 'hidden temp list must not overwrite #accountList');
  assert(run("findTempMailbox('beta@arthur6.com').starred") === true, 'cache should still record starred state');

  process.stdout.write('OK');
})().catch((err) => {
  console.error(err);
  process.exit(1);
});
"""

        result = subprocess.run(
            ["node", "-e", node_script, "--", str(temp_js_path)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=False,
        )

        self.assertEqual(
            result.returncode,
            0,
            msg=f"node stdout:\n{result.stdout}\nnode stderr:\n{result.stderr}",
        )


if __name__ == "__main__":
    unittest.main()
